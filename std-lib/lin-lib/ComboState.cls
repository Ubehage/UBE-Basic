VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ComboState"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One window of Windows' kind COMBOBOX: a text part (a window of its own, or drawn here) and a list (a window of its own: ListState.cls), that
' stays under the text or drops down.
Option Explicit

Private mWnd As LongLong
Private mStyle As Long
Private mRight As Boolean         ' WS_EX_RIGHT: the button at the left, the texts at the right
Private mKind As Long             ' 1 text and list, 2 text and a list that drops, 3 a list that drops
Private mDraws As Long            ' who draws: 0 this, 1 the parent, 2 the parent with a height for each item
Private mTexts As Boolean         ' the items are texts
Private mEdit As LongLong         ' the text part, 0 for kind 3
Private mEditProc As LongLong
Private mList As LongLong
Private mFont As LongLong
Private mHigh As Long             ' the height of the text part
Private mDropHigh As Long         ' how high the list may be
Private mDropWide As Long         ' CB_SETDROPPEDWIDTH
Private mDown As Boolean          ' the list is open
Private mPressed As Boolean       ' the mouse is held on the button
Private mHeld As Boolean          ' and from there it may go into the list
Private mWas As Long              ' the chosen item when the list opened
Private mByKey As Boolean         ' a key chose the item
Private mSetting As Boolean       ' the text changes, and not by the user
Private mPlacing As Boolean
Private mExtended As Boolean      ' CB_SETEXTENDEDUI
Private mHasFocus As Boolean
Private mQuiet As Boolean         ' WM_SETREDRAW 0

Friend Sub Start(ByVal hWnd As LongLong, ByVal Place As LongLong)
    mWnd = hWnd
    mStyle = MemLong(Place + 48)                   ' CREATESTRUCT
    mKind = mStyle And 3
    If (mStyle And &H10) <> 0 Then mDraws = 1
    If (mStyle And &H20) <> 0 Then mDraws = 2
    If mDraws = 0 Then mStyle = mStyle Or &H200    ' CBS_HASSTRINGS
    mTexts = (mStyle And &H200) <> 0
    mWas = -1
    ' (the bars are the list's)
    Win32.SetWindowLongPtrW hWnd, -16, (Win32.GetWindowLongPtrW(hWnd, -16) And Not &H300000) Or (mStyle And &H200)
End Sub

Private Function Parent() As LongLong
    Parent = Win32.GetAncestor(mWnd, 1)
End Function

Private Function IdOf() As Long
    IdOf = Win32.GetWindowLongPtrW(mWnd, -12) And 65535
End Function

Private Sub Tell(ByVal Code As Long)
    Win32.SendMessageW Parent(), 273, IdOf() Or CLngLng(Code) * 65536, mWnd         ' WM_COMMAND
End Sub

Private Function Ask(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    Ask = Win32.SendMessageW(mList, Msg, W, L)
End Function

Private Function Current() As Long
    Current = Ask(&H188, 0, 0)
End Function

' ---------------------------------------------------------------- the parts

Private Sub MakeParts()
    Dim style As Long, ex As Long
    MeasureFont
    If mDraws > 0 Then mHigh = AskHeight()
    ex = Win32.GetWindowLongPtrW(mWnd, -20) And &H7000
    mRight = (ex And &H1000) <> 0
    If mKind <> 3 Then
        ' ES_NOHIDESEL, ES_AUTOHSCROLL, ES_OEMCONVERT, ES_UPPERCASE, ES_LOWERCASE; ES_RIGHT
        style = &H50000100 Or (mStyle And &H40) * 2 Or IIf(mRight, 2, 0) Or (mStyle And &H80) * 8 Or (mStyle And &H6000) \ 1024
        mEdit = Win32.CreateWindowExW(ex, StrPtr(ComboEditClass), 0, style, 0, 0, 0, 0, mWnd, 1001, SysInstance(), 0)
        mEditProc = Win32.SetWindowLongPtrW(mEdit, -4, AddressOf ComboBoxes.ComboEditProc)
    End If
    ' LBS_COMBOBOX and LBS_NOTIFY; LBS_HASSTRINGS, LBS_SORT, LBS_OWNERDRAW..., LBS_NOINTEGRALHEIGHT, LBS_DISABLENOSCROLL
    style = &H8001& Or (mStyle And &H200000) Or (mStyle And &H30) Or IIf(mTexts, &H40, 0) Or (mStyle And &H100) \ 128 Or (mStyle And &H400) \ 4 Or _
        (mStyle And &H800) * 2
    If mKind = 1 Then
        mList = Win32.CreateWindowExW(512 Or ex, StrPtr(ComboListClass), 0, style Or &H54000000, 0, 0, 0, 0, mWnd, 1000, SysInstance(), mWnd)
    Else
        mList = Win32.CreateWindowExW(&H8000088 Or ex, StrPtr(ComboListClass), 0, style Or &H80800000, 0, 0, 0, 0, 0, 0, SysInstance(), mWnd)
    End If
End Sub

' The window's extended style changed: its parts turn too.
Private Sub Turned()
    Dim ex As Long
    If mList = 0 Then Exit Sub
    ex = Win32.GetWindowLongPtrW(mWnd, -20) And &H7000
    mRight = (ex And &H1000) <> 0
    If mEdit <> 0 Then TurnPart mEdit, ex
    TurnPart mList, ex
    Settle False
End Sub

Private Sub TurnPart(ByVal Part As LongLong, ByVal Ex As Long)
    Win32.SetWindowLongPtrW Part, -20, (Win32.GetWindowLongPtrW(Part, -20) And Not &H7000^) Or Ex
    Win32.SetWindowPos Part, 0, 0, 0, 0, 0, 55                                      ' SWP_FRAMECHANGED and nothing else
    Win32.InvalidateRect Part, 0, 1
End Sub

' WM_MEASUREITEM: how high the parent wants the text part.
Private Function AskHeight() As Long
    Dim m(0 To 3) As LongLong
    MemLong(VarPtr(m(0))) = 3
    MemLong(VarPtr(m(0)) + 4) = IdOf()
    MemLong(VarPtr(m(1))) = -1
    MemLong(VarPtr(m(2))) = mHigh
    Win32.SendMessageW Parent(), 44, IdOf(), VarPtr(m(0))
    AskHeight = MemLong(VarPtr(m(2)))
End Function

Private Sub MeasureFont()
    Dim tm(0 To 14) As Long, dc As LongLong, old As LongLong
    dc = Win32.GetDC(mWnd)
    If mFont <> 0 Then old = Win32.SelectObject(dc, mFont)
    Win32.GetTextMetricsW dc, VarPtr(tm(0))
    If mFont <> 0 Then Win32.SelectObject dc, old
    Win32.ReleaseDC mWnd, dc
    mHigh = tm(0) + 2
End Sub

' The size, the font or CB_SETDROPPEDWIDTH changed. An open list closes without a word.
Private Sub PlaceAgain(ByVal NewHeight As Boolean)
    If mList = 0 Then Exit Sub
    If mDown Then
        ListPart().ChooseAgain mWas
        HideList
    End If
    If mDraws = 0 Then MeasureFont
    Settle NewHeight
    Complete
End Sub

' Places the parts. A box that drops is as high as its text part; what it is made higher is for the list.
Private Sub Settle(ByVal NewHeight As Boolean)
    Dim r(0 To 3) As Long
    If mPlacing Or mList = 0 Then Exit Sub
    mPlacing = True
    Win32.GetWindowRect mWnd, VarPtr(r(0))
    If NewHeight And (mKind = 1 Or r(3) - r(1) <> mHigh + 6) Then mDropHigh = r(3) - r(1) - mHigh - 6
    If mKind <> 1 Then
        If r(3) - r(1) <> mHigh + 6 Then Win32.SetWindowPos mWnd, 0, 0, 0, r(2) - r(0), mHigh + 6, 22
        Win32.SetWindowPos mList, 0, 0, 0, LargerOf(r(2) - r(0), mDropWide), LargerOf(mDropHigh, 0), 22
    Else
        Win32.SetWindowPos mList, 0, 0, mHigh + 6, r(2) - r(0), LargerOf(mDropHigh, 0), 20
    End If
    If mEdit <> 0 Then Win32.SetWindowPos mEdit, 0, IIf(mRight And mKind = 2, 21, 3), 3, LargerOf(r(2) - r(0) - IIf(mKind = 1, 6, 23), 0), mHigh, 20
    mPlacing = False
    Win32.InvalidateRect mWnd, 0, 1
End Sub

Private Function LargerOf(ByVal A As Long, ByVal B As Long) As Long
    LargerOf = IIf(A > B, A, B)
End Function

Private Function ListPart() As ListState
    Set ListPart = ListBoxes.ListAt(Win32.GetWindowLongPtrW(mList, 0))
End Function

' COMBOBOXINFO.
Friend Sub GiveInfo(ByVal Address As LongLong)
    Dim r(0 To 3) As Long
    Win32.GetClientRect mWnd, VarPtr(r(0))
    MemLong(Address + 4) = 3: MemLong(Address + 8) = 3
    MemLong(Address + 12) = r(2) - IIf(mKind = 1, 3, 20): MemLong(Address + 16) = 3 + mHigh
    MemZero Address + 20, 20
    If mKind = 1 Then
        MemLong(Address + 36) = &H8000&            ' STATE_SYSTEM_INVISIBLE
    Else
        ButtonPlace r
        MemCopy Address + 20, VarPtr(r(0)), 16
        MemLong(Address + 36) = IIf(mPressed, 8, 0)
    End If
    MemLongLong(Address + 40) = mWnd: MemLongLong(Address + 48) = mEdit: MemLongLong(Address + 56) = mList
End Sub

Private Sub ButtonPlace(R() As Long)
    Win32.GetClientRect mWnd, VarPtr(R(0))
    If mRight Then
        R(0) = 3: R(2) = 3 + Win32.GetSystemMetrics(2)
    Else
        R(2) = R(2) - 2: R(0) = R(2) - Win32.GetSystemMetrics(2)
    End If
    R(1) = 2: R(3) = mHigh + 4
End Sub

' ---------------------------------------------------------------- the messages

Friend Function Message(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    Select Case Msg
    Case &H140 To &H164: Message = ComboMessage(Msg, W, L)
    Case 1                                         ' WM_CREATE
        MakeParts
    Case 5                                         ' WM_SIZE
        If Not mPlacing Then PlaceAgain True                 ' (CB_SETITEMHEIGHT does not last)
    Case 15, 792: PaintAll W                       ' WM_PAINT, WM_PRINTCLIENT
    Case 20: Message = 1: If mRight And mKind <> 1 Then EraseEdge W                  ' WM_ERASEBKGND
    Case 7                                         ' WM_SETFOCUS
        If mEdit <> 0 Then Win32.SetFocus mEdit Else GotFocus
    Case 8                                         ' WM_KILLFOCUS
        If mEdit = 0 Then LostFocus
    Case 10                                        ' WM_ENABLE
        If mDown And W = 0 And Not mHasFocus Then ShutList True: Tell 1: ShowCurrent
        If mEdit <> 0 Then Win32.EnableWindow mEdit, W
        Win32.EnableWindow mList, W
        Win32.InvalidateRect mWnd, 0, 1
    Case 11                                        ' WM_SETREDRAW
        mQuiet = (W = 0)
    Case 12, 13, 14                                ' WM_SETTEXT, WM_GETTEXT, WM_GETTEXTLENGTH
        Message = TextMessage(Msg, W, L)
    Case 768 To 772                                ' WM_CUT, WM_COPY, WM_PASTE, WM_CLEAR, WM_UNDO
        If mEdit <> 0 Then Message = Win32.SendMessageW(mEdit, Msg, W, L)
    Case 48                                        ' WM_SETFONT
        mFont = W
        If mEdit <> 0 Then Win32.SendMessageW mEdit, 48, W, 0
        Ask 48, W, 0
        PlaceAgain False
    Case 125: If W = -20 Then Turned               ' WM_STYLECHANGED
    Case 49: Message = mFont                       ' WM_GETFONT
    Case 135: Message = 129                        ' WM_GETDLGCODE: the arrows and letters
    Case 256: Message = KeyDown(W, False)
    Case 258: If mEdit = 0 Then Typed W
    Case 260                                       ' WM_SYSKEYDOWN
        If Not KeyDown(W, True) Then Message = Win32.DefWindowProcW(mWnd, Msg, W, L)
    Case 273: If L <> 0 Then PartTells L, (W \ 65536) And 65535
    Case 307, 308, 312                             ' WM_CTLCOLOREDIT, WM_CTLCOLORLISTBOX, WM_CTLCOLORSTATIC
        Message = Win32.SendMessageW(Parent(), Msg, W, L)
    Case 43, 44, 45, 57                            ' WM_DRAWITEM, WM_MEASUREITEM, WM_DELETEITEM, WM_COMPAREITEM of the list
        MemLong(L + 4) = IdOf()
        If Msg <> 44 Then MemLongLong(L + IIf(Msg = 43, 24, IIf(Msg = 45, 16, 8))) = mWnd
        Message = Win32.SendMessageW(Parent(), Msg, IdOf(), L)
    Case 512 To 515: MouseMessage Msg, SignedWord(L), SignedWord(L \ 65536)
    Case 522: Message = Wheel(Msg, W, L)
    Case 130                                       ' WM_NCDESTROY
        If mKind <> 1 Then Win32.DestroyWindow mList
        Message = Win32.DefWindowProcW(mWnd, Msg, W, L)
    Case Else
        Message = Win32.DefWindowProcW(mWnd, Msg, W, L)
    End Select
End Function

Private Function SignedWord(ByVal N As LongLong) As Long
    SignedWord = N And 65535
    If SignedWord > 32767 Then SignedWord = SignedWord - 65536
End Function

Private Function ComboMessage(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    Dim r(0 To 3) As Long, i As Long
    Select Case Msg
    Case &H140: If mEdit <> 0 Then ComboMessage = Win32.SendMessageW(mEdit, 176, W, L) Else ComboMessage = -1                    ' EM_GETSEL
    Case &H141: If mEdit <> 0 Then Win32.SendMessageW mEdit, 197, W, 0
        ComboMessage = 1
    Case &H142
        ComboMessage = -1
        If mEdit <> 0 Then Win32.SendMessageW mEdit, 177, SignedWord(L), SignedWord(L \ 65536): ComboMessage = 1
    Case &H143, &H14A
        ComboMessage = Ask(IIf(Msg = &H143, &H180, &H181), W, L)
        If ComboMessage >= 0 And mWas >= ComboMessage Then mWas = mWas + 1
        If mDraws > 0 Then Win32.InvalidateRect mWnd, 0, 1                         ' (WM_DRAWITEM gives the item's number)
    Case &H144
        i = Current()
        ComboMessage = Ask(&H182, W, L)
        If ComboMessage >= 0 And mWas >= W Then If mWas = W Then mWas = -1 Else mWas = mWas - 1
        If i >= 0 And Current() < 0 And (ComboMessage > 0 Or mEdit = 0) Then ShowCurrent
        If mDraws > 0 Then Win32.InvalidateRect mWnd, 0, 1
    Case &H146: ComboMessage = Ask(&H18B, 0, 0)
    Case &H147: ComboMessage = Current()
    Case &H148: ComboMessage = Ask(&H189, W, L)
    Case &H149: ComboMessage = Ask(&H18A, W, L)
    Case &H14B
        mWas = -1
        Ask &H184, 0, 0
        PutText ""
        ComboMessage = 1
        Win32.InvalidateRect mWnd, 0, 1
    Case &H14C: ComboMessage = Ask(&H18F, W, L)
    Case &H14D
        ComboMessage = Ask(&H18C, W, L)
        ShowCurrent
    Case &H14E
        ComboMessage = Ask(&H186, W, L)
        If ComboMessage >= 0 Then Ask &H197, W, 0
        ShowCurrent
    Case &H14F
        If mKind <> 1 Then If W <> 0 Then OpenList Else ShutList False
        ComboMessage = 1
    Case &H150: ComboMessage = Ask(&H199, W, L)
    Case &H151: ComboMessage = Ask(&H19A, W, L)
    Case &H152
        Win32.GetWindowRect mWnd, VarPtr(r(0))
        r(2) = r(0) + LargerOf(r(2) - r(0), mDropWide): r(3) = r(1) + mHigh + 6 + mDropHigh
        MemCopy L, VarPtr(r(0)), 16
        ComboMessage = 1
    Case &H153
        If W = -1 Then
            mHigh = L
            Settle False
        Else
            ComboMessage = Ask(&H1A0, W, L)
        End If
    Case &H154: If W = -1 Then ComboMessage = mHigh Else ComboMessage = Ask(&H1A1, W, L)
    Case &H155: If mKind = 1 Then ComboMessage = -1 Else mExtended = W <> 0
    Case &H156: ComboMessage = -CLng(mExtended)
    Case &H157: ComboMessage = -CLng(mDown Or mKind = 1)
    Case &H158: ComboMessage = Ask(&H1A2, W, L)
    Case &H159: ComboMessage = Ask(&H1A5, W, L)
    Case &H15A: ComboMessage = Ask(&H1A6, W, L)
    Case &H15B: ComboMessage = Ask(&H18E, W, L)
    Case &H15C: ComboMessage = Ask(&H197, W, L)
    Case &H15D: ComboMessage = Ask(&H193, W, L)
    Case &H15E: ComboMessage = Ask(&H194, W, L)
    Case &H15F, &H160
        If mKind = 1 Then ComboMessage = -1: Exit Function
        If W = 0 Then Msg = &H15F
        Win32.GetWindowRect mWnd, VarPtr(r(0))
        ComboMessage = LargerOf(r(2) - r(0), IIf(Msg = &H160, W, mDropWide))
        If Msg = &H160 Then i = mDropWide: mDropWide = ComboMessage: If i <> mDropWide Then PlaceAgain False
    Case &H161: ComboMessage = Ask(&H1A8, W, L)
    Case &H164: GiveInfo L: ComboMessage = 1
    End Select
End Function

Private Function TextMessage(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    Dim s As LongLong, n As LongLong
    If mEdit <> 0 Then
        mSetting = Msg = 12
        TextMessage = Win32.SendMessageW(mEdit, Msg, W, L)
        mSetting = False
        Exit Function
    End If
    If Msg = 12 Then TextMessage = -1: Exit Function
    s = CurrentText()
    n = StrLenB(s) \ 2
    If Msg = 13 And W > 0 Then
        If n >= W Then n = W - 1
        If n > 0 Then MemCopy L, s, n * 2
        MemInteger(L + n * 2) = 0
    End If
    StrFree s
    TextMessage = n
End Function

' The text of the chosen item: a string of its own, or 0.
Private Function CurrentText() As LongLong
    CurrentText = ItemText(Current())
End Function

Private Function ItemText(ByVal At As Long) As LongLong
    If At < 0 Or Not mTexts Then Exit Function
    ItemText = StrAlloc(Ask(&H18A, At, 0) * 2)
    Ask &H189, At, ItemText
End Function

' ---------------------------------------------------------------- what is chosen

' The text part shows the chosen item.
Private Sub ShowCurrent()
    Dim s As LongLong
    If mEdit = 0 Then Win32.InvalidateRect mWnd, 0, 1: Exit Sub
    If mTexts Then s = CurrentText(): PutText StrTake(s)
    If mHasFocus Then Win32.SendMessageW mEdit, 177, 0, -1                          ' EM_SETSEL
End Sub

Private Sub PutText(ByVal Text As String)
    If mEdit = 0 Then Exit Sub
    mSetting = True
    Win32.SetWindowTextW mEdit, StrPtr(Text & "")
    mSetting = False
End Sub

' The mouse chose an item.
Private Sub Picked()
    Tell 9
    If mDown Then CloseList
    Tell 1
    ShowCurrent
End Sub

' What the list and the text part say.
Private Sub PartTells(ByVal Part As LongLong, ByVal Code As Long)
    Dim moved As Boolean
    If Part = mEdit Then
        Select Case Code
        Case &H100: GotFocus                       ' EN_SETFOCUS
        Case &H200: LostFocus
        Case &H400: If Not mSetting Then Tell 6    ' EN_UPDATE: CBN_EDITUPDATE
        Case &H300                                 ' EN_CHANGE: CBN_EDITCHANGE
            If Not mSetting Then
                Tell 5
                Follow
            End If
        End Select
    Else
        Select Case Code
        Case 1                                     ' LBN_SELCHANGE
            If mByKey Then
                If mEdit = 0 Then Win32.InvalidateRect mWnd, 0, 1
                If Not mDown Then Tell 9
                Tell 1
                ShowCurrent
                mWas = Current()
            Else
                Picked
            End If
        Case 2: Tell 2                             ' LBN_DBLCLK
        Case 3: ShutList False                     ' LBN_SELCANCEL
        ' (ListState: the mouse button went down in the list that stays open, and it went up outside the list)
        Case 101: mWas = Current()
        Case 100
            moved = Current() <> mWas
            ListPart().ChooseAgain mWas
            Picked
            If moved Then Tell 9: Tell 1
        End Select
    End If
End Sub

' The user typed: no item is chosen, but the first one that begins with the text is shown.
Private Sub Follow()
    Dim i As Long
    i = LargerOf(Matching(False), 0)
    Ask &H186, -1, 0
    Ask &H19E, i, 0
    Ask &H197, i, 0
End Sub

' The first item that begins with the text, or -1; WholeFirst: one that is the text comes before it.
Private Function Matching(ByVal WholeFirst As Boolean) As Long
    Dim n As LongLong, s As LongLong
    n = Win32.GetWindowTextLengthW(mEdit)
    s = StrAlloc(n * 2)
    Win32.GetWindowTextW mEdit, s, n + 1
    Matching = -1
    If n > 0 Then
        If WholeFirst Then Matching = Ask(&H1A2, -1, s)
        If Matching < 0 Then Matching = Ask(&H18F, -1, s)
    End If
    StrFree s
End Function

' ---------------------------------------------------------------- the list that drops

Private Sub OpenList()
    Dim r(0 To 3) As Long, high As Long, one As Long, n As Long, y As Long
    If mKind = 1 Or mDown Then Exit Sub
    Tell 7
    If mEdit <> 0 Then
        Ask &H186, Matching(False), 0
        Complete
    End If
    mWas = Current()
    ListPart().ForgetTyped
    mDown = True
    one = LargerOf(Ask(&H1A1, 0, 0), 1)
    n = Ask(&H18B, 0, 0)
    high = mDropHigh - 2
    If (mStyle And &H400) = 0 Then high = (high \ one) * one
    If n > 0 And n * CLngLng(one) < high Then high = n * one
    If high < 0 Then high = 0
    ' (before the list gets its size: Windows scrolls by the old one)
    If mWas >= 0 Then Ask &H186, mWas, 0: Ask &H197, mWas, 0 Else Ask &H19E, IIf(mEdit = 0, -1, 0), 0
    Win32.GetWindowRect mWnd, VarPtr(r(0))
    y = r(3)
    If y + high + 2 > Win32.GetSystemMetrics(1) Then If r(1) - high - 2 >= 0 Then y = r(1) - high - 2
    Win32.SetWindowPos mList, -1, r(0), y, LargerOf(r(2) - r(0), mDropWide), high + 2, &H50           ' SWP_NOACTIVATE, SWP_SHOWWINDOW
    If mEdit = 0 Then Ask &H1A3, 0, 0                                               ' LBCB_CARETON
    If mHeld Then Win32.SetCapture mWnd Else Win32.SetCapture mList
    Win32.InvalidateRect mWnd, 0, 1
End Sub

' Closes it. Not Taken: what was chosen before is chosen again.
Private Sub ShutList(ByVal Taken As Boolean)
    Dim was As Long
    If Not mDown Then Exit Sub
    was = mWas
    If Taken And Current() <> was Then Tell 9
    Tell IIf(Taken, 9, 10)
    ListPart().ChooseAgain IIf(Taken, Current(), mWas)
    CloseList
    If Taken And Current() <> was Then Tell 1: ShowCurrent
End Sub

' An item that begins with the text gives it the rest.
Private Sub Complete()
    Dim i As Long
    If mKind <> 2 Then Exit Sub
    i = Matching(True)
    If i < 0 Then Exit Sub
    PutText StrTake(ItemText(i))
    Win32.SendMessageW mEdit, 177, 0, -1
End Sub

Private Sub CloseList()
    Complete
    HideList
    Tell 8
End Sub

Private Sub HideList()
    If Not mDown Then Exit Sub
    mDown = False
    mPressed = False: mHeld = False
    Win32.ReleaseCapture
    Win32.ShowWindow mList, 0
    If mEdit = 0 Then Ask &H1A4, 0, 0              ' LBCB_CARETOFF
    Win32.InvalidateRect mWnd, 0, 1
End Sub

' ---------------------------------------------------------------- focus, keys and the mouse

Private Sub GotFocus()
    If mHasFocus Then Exit Sub
    mHasFocus = True
    ListPart().ForgetTurns
    If mEdit <> 0 Then Win32.SendMessageW mEdit, 177, 0, -1 Else ListPart().CaretToChosen: Win32.InvalidateRect mWnd, 0, 1
    Tell 3
End Sub

Private Sub LostFocus()
    If Not mHasFocus Then Exit Sub
    If mDown Then ShutList False Else If mKind <> 1 Then Tell 10
    mHasFocus = False
    ListPart().ForgetTyped
    ListPart().ForgetTurns
    If mEdit <> 0 Then Win32.SendMessageW mEdit, 177, 0, 0 Else Win32.InvalidateRect mWnd, 0, 1
    Tell 4
End Sub

' A message to the text part.
Friend Function EditMessage(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    Select Case Msg
    Case 256: If KeyDown(W, False) Then Exit Function
    Case 260: If KeyDown(W, True) Then Exit Function
    Case 258: If W = 13 Or W = 27 Then Finish W = 13: Exit Function
    Case 522: EditMessage = Wheel(Msg, W, L): Exit Function
    End Select
    EditMessage = Win32.CallWindowProcW(mEditProc, mEdit, Msg, W, L)
End Function

' Enter, or Esc.
Private Sub Finish(ByVal Taken As Boolean)
    If mKind = 1 And Taken Then Tell 9
    If mDown Then ShutList Taken
End Sub

' True: the key is for the list.
Private Function KeyDown(ByVal Key As Long, ByVal Alt As Boolean) As Boolean
    Select Case Key
    Case 33 To 40
        If mExtended And Not mDown And Not Alt And (mEdit = 0 Or Key = 33 Or Key = 34 Or Key = 38 Or Key = 40) Then
            KeyDown = True
            If mEdit <> 0 Then
                If Key >= 38 Then OpenList
            ElseIf Key >= 39 Then
                If Ask(&H18B, 0, 0) > 0 Then OpenList
            End If
            Exit Function
        End If
    End Select
    Select Case Key
    Case 38, 40
        KeyDown = True
        If Alt Then If mDown Then ShutList Not mExtended Or mEdit = 0 Else OpenList
        If Alt Then Exit Function
    Case 33, 34: KeyDown = True
    Case 35, 36, 37, 39: KeyDown = mEdit = 0
    Case 115
        If mExtended Then Exit Function
        If mDown Then ShutList True Else OpenList
        KeyDown = True: Exit Function
    Case 13, 27
        If mEdit = 0 Then Finish Key = 13          ' (else when the letter comes)
        KeyDown = True: Exit Function
    End Select
    If Alt Or Not KeyDown Then KeyDown = False: Exit Function
    mByKey = True
    Ask 256, Key, 0
    mByKey = False
End Function

Private Sub Typed(ByVal Char As Long)
    mByKey = True
    Ask 258, Char, 0
    mByKey = False
End Sub

Private Function Wheel(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    Dim n As Long
    Wheel = 1
    If mDown Then Ask Msg, W, L: Exit Function
    If mKind = 1 Then Ask Msg, W, L: Exit Function
    If mExtended Then Exit Function
    n = ListPart().Turns(SignedWord(W \ 65536), 120)
    For n = 1 To Abs(n): KeyDown IIf(SignedWord(W \ 65536) < 0, 40, 38), False: Next
End Function

Private Sub MouseMessage(ByVal Msg As Long, ByVal X As Long, ByVal Y As Long)
    Dim r(0 To 3) As Long, p(0 To 1) As Long
    Select Case Msg
    Case 513, 515
        If Win32.GetFocus() <> mWnd And Win32.GetFocus() <> mEdit Or mEdit = 0 Then Win32.SetFocus mWnd
        If mKind = 1 Then Exit Sub
        If mDown Then ShutList True: Exit Sub
        ButtonPlace r
        If mKind = 2 Then If X < r(0) Or X >= r(2) Or Y < r(1) Or Y >= r(3) Then Exit Sub
        mPressed = True: mHeld = True
        OpenList
    Case 512
        If Not mHeld Then Exit Sub
        If mPressed Then
            ButtonPlace r
            If X < r(0) Or Y < r(1) Or X >= r(2) Or Y >= r(3) Then mPressed = False: Win32.InvalidateRect mWnd, VarPtr(r(0)), 0
        End If
        p(0) = X: p(1) = Y
        Win32.ClientToScreen mWnd, VarPtr(p(0))
        Win32.ScreenToClient mList, VarPtr(p(0))
        Win32.GetClientRect mList, VarPtr(r(0))
        If p(0) >= 0 And p(1) >= 0 And p(0) < r(2) And p(1) < r(3) Then
            ' (the list goes on with it)
            mPressed = False: mHeld = False
            If Ask(&H18B, 0, 0) = 0 Or Ask(&H1A9, 0, (p(0) And 65535) Or CLngLng(p(1) And 65535) * 65536) > 65535 Then Win32.ReleaseCapture: Exit Sub
            Win32.SetCapture mList
            Ask 513, 1, (p(0) And 65535) Or CLngLng(p(1) And 65535) * 65536
            Win32.InvalidateRect mWnd, 0, 1
        End If
    Case 514
        If Not mHeld Then Exit Sub
        mPressed = False: mHeld = False
        If mDown Then Win32.SetCapture mList
        Win32.InvalidateRect mWnd, 0, 1
    End Select
End Sub

' ---------------------------------------------------------------- drawing

Private Sub PaintAll(ByVal Given As LongLong)
    Dim ps(0 To 8) As LongLong, dc As LongLong, r(0 To 3) As Long, brush As LongLong
    dc = Given
    If dc = 0 Then dc = Win32.BeginPaint(mWnd, VarPtr(ps(0)))
    If Not mQuiet Then
        Win32.GetClientRect mWnd, VarPtr(r(0))
        r(3) = mHigh + 6
        If StylesOn(mWnd) Then
            StyledLines dc, r, GroundOf(mWnd), True
        Else
            Win32.DrawEdge dc, VarPtr(r(0)), 10, 15                                ' EDGE_SUNKEN, BF_RECT
        End If
        r(0) = 2: r(1) = 2: r(2) = r(2) - 2: r(3) = mHigh + 4
        If mKind <> 1 Then If mRight Then r(0) = r(0) + Win32.GetSystemMetrics(2) Else r(2) = r(2) - Win32.GetSystemMetrics(2)
        If mKind = 3 And mRight Then r(0) = r(0) + 1: r(2) = r(2) + 1
        brush = Win32.SendMessageW(Parent(), IIf(Win32.IsWindowEnabled(mWnd) = 0, 312, 307), dc, mWnd)
        Win32.FillRect dc, VarPtr(r(0)), brush
        If mKind = 3 Then DrawText1 dc, r
        If mKind <> 1 Then DrawButton dc
    End If
    If Given = 0 Then Win32.EndPaint mWnd, VarPtr(ps(0))
End Sub

' A button at the left leaves a line free beside the edge, which PaintAll does not touch (Windows' own neither: it stays as a new window is, white).
Private Sub EraseEdge(ByVal Dc As LongLong)
    Dim r(0 To 3) As Long
    r(0) = 2: r(1) = 2: r(2) = 3: r(3) = mHigh + 4
    Win32.FillRect Dc, VarPtr(r(0)), Win32.GetSysColorBrush(5)                       ' COLOR_WINDOW
End Sub

' The chosen item in a box without a text part of its own.
Private Sub DrawText1(ByVal Dc As LongLong, R() As Long)
    Dim old As LongLong, s As LongLong, lit As Boolean, back As Long, saved As Long, brush As LongLong, size As LongLong
    R(0) = R(0) + 1: R(1) = R(1) + 1: R(2) = R(2) - 1: R(3) = R(3) - 1
    lit = mHasFocus And Not mDown
    If mFont <> 0 Then old = Win32.SelectObject(Dc, mFont)
    If lit Then
        Win32.SetTextColor Dc, Win32.GetSysColor(14): Win32.SetBkColor Dc, Win32.GetSysColor(13)
    ElseIf mDraws = 0 And Win32.IsWindowEnabled(mWnd) = 0 Then
        Win32.SetTextColor Dc, Win32.GetSysColor(17)
    End If
    If mDraws > 0 Then
        LetDraw Dc, R, lit
        If mFont <> 0 Then Win32.SelectObject Dc, old
        Exit Sub
    End If
    back = Win32.SetBkColor(Dc, 0)
    Win32.SetBkColor Dc, back
    brush = Win32.CreateSolidBrush(back)
    Win32.FillRect Dc, VarPtr(R(0)), brush
    Win32.DeleteObject brush
    s = CurrentText()
    If s <> 0 Then
        saved = Win32.SaveDC(Dc)
        Win32.IntersectClipRect Dc, R(0), R(1), R(2), R(3)
        If (Win32.GetWindowLongPtrW(mWnd, -20) And &H2000) <> 0 Then Win32.SetTextAlign Dc, 256      ' WS_EX_RTLREADING, TA_RTLREADING
        If mRight Then Win32.GetTextExtentPoint32W Dc, s, StrLenB(s) \ 2, VarPtr(size)
        Win32.TextOutW Dc, IIf(mRight, R(2) - 1 - MemLong(VarPtr(size)), R(0) + 1), R(1) + 1, s, StrLenB(s) \ 2
        Win32.RestoreDC Dc, saved
    End If
    StrFree s
    If lit Then Win32.DrawFocusRect Dc, VarPtr(R(0))
    If mFont <> 0 Then Win32.SelectObject Dc, old
End Sub

' WM_DRAWITEM: the parent draws the text part.
Private Sub LetDraw(ByVal Dc As LongLong, R() As Long, ByVal Lit As Boolean)
    Dim d(0 To 7) As LongLong, i As Long
    i = Current()
    MemLong(VarPtr(d(0))) = 3
    MemLong(VarPtr(d(0)) + 4) = IdOf()
    MemLong(VarPtr(d(1))) = i
    MemLong(VarPtr(d(1)) + 4) = 1
    MemLong(VarPtr(d(2))) = &H1000 Or IIf(Lit, 17, 0) Or IIf(Win32.IsWindowEnabled(mWnd) = 0, 4, 0)
    d(3) = mWnd: d(4) = Dc
    MemCopy VarPtr(d(5)), VarPtr(R(0)), 16
    If i >= 0 Then d(7) = Ask(&H199, i, 0) Else d(7) = -1
    Win32.SendMessageW Parent(), 43, IdOf(), VarPtr(d(0))
End Sub

Private Sub DrawButton(ByVal Dc As LongLong)
    Dim r(0 To 3) As Long, state As Long
    ButtonPlace r
    If mPressed Then state = GLYPH_PUSHED Or GLYPH_FLAT
    If StylesOn(mWnd) Then
        state = GroundOf(mWnd)
        LookFill Dc, r(0), r(1), r(2), r(3), state
        LookArrow Dc, r, GLYPH_DOWN, LookColor(IIf(IsDark(state), LOOK_DARK, LOOK_LIGHT), IIf(Win32.IsWindowEnabled(mWnd) = 0, LC_OFFARROW, LC_ARROW))
        Exit Sub
    End If
    If Win32.IsWindowEnabled(mWnd) = 0 Then state = state Or GLYPH_OFF
    GlyphCombo Dc, r, state
End Sub
