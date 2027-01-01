VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DropList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What ComboBox and DriveListBox share: Windows' combo box. Its text part and its list are windows of their own, whose messages come here too.
Option Explicit
Inherits ListControl
Hides MouseDown MouseMove MouseUp MouseWheel MouseTilt MouseEnter MouseLeave MouseHover MouseCancel TouchDown TouchMove TouchUp TouchCancel Zoom Rotate

Private mKind As Long             ' 1 text and list, 2 text with a list that drops, 3 a list that drops
Private mCutting As Boolean
Private mEdit As LongLong         ' the text part, 0 for kind 3
Private mEditProc As LongLong
Private mList As LongLong
Private mListProc As LongLong
Private mRow As Long              ' the least height of an item that UBE draws, 0: Windows draws them
Private mFrom As Long             ' the chosen item when the list dropped
Private mWas As String            ' and the text
Private mOpened As Boolean        ' it opened just now
Private mGiveUp As Boolean        ' it closes, and what was chosen in it does not count
Private mTyped As Boolean         ' the user changed the text: Change is to come
Private mTwice As Boolean         ' and DblClick

Friend Property Get IsLocked() As Boolean
End Property

Friend Property Get Kind() As Long
    Kind = mKind
End Property

Friend Property Get EditPart() As LongLong
    EditPart = mEdit
End Property

Friend Property Get SideStyles() As Long
    SideStyles = &H7000
End Property

Friend Sub MakeDrop(ByVal NewKind As Long, ByVal Style As Long, ByVal Text As String, ByVal Row As Long)
    Dim i(0 To 15) As Long, ex As Long                                     ' COMBOBOXINFO
    mKind = NewKind: mRow = Row: mFrom = -1: mEdit = 0: mList = 0
    Style = Style Or &H210040 Or mKind                                     ' WS_TABSTOP, WS_VSCROLL, CBS_AUTOHSCROLL
    If Row > 0 Then Style = Style Or &H210                                 ' CBS_OWNERDRAWFIXED, CBS_HASSTRINGS
    MakeNative Win32.ComboClass(), Style, ex, ""
    i(0) = 64
    If Win32.GetComboBoxInfo(Handle, VarPtr(i(0))) = 0 Then RaiseNumber 7
    mList = MemLongLong(VarPtr(i(14)))
    mListProc = TakePart(mList)
    If mKind <> 3 Then
        mEdit = MemLongLong(VarPtr(i(12)))
        mEditProc = TakePart(mEdit)
        If Text <> "" Then Win32.SetWindowTextW mEdit, StrPtr(Text)
    End If
    RowsAgain
    PlaceChanged
End Sub

Private Function TakePart(ByVal hWnd As LongLong) As LongLong
    MarkWindow hWnd, ObjPtr(Me)
    If ProjectCarried Then
        TakePart = Win32.SetWindowLongPtrW(hWnd, -4, AddressOf CountedProc)
    Else
        TakePart = Win32.SetWindowLongPtrW(hWnd, -4, AddressOf WindowProc)
    End If
End Function

Private Sub RowsAgain()
    Dim dc As LongLong, size As LongLong, old As LongLong, h As Long
    dc = Win32.GetDC(Handle)
    old = Win32.SelectObject(dc, OwnFont.Handle())
    Win32.GetTextExtentPoint32W dc, StrPtr("X"), 1, VarPtr(size)
    Win32.SelectObject dc, old
    Win32.ReleaseDC Handle, dc
    h = size \ 4294967296^ + 2
    If h < mRow Then h = mRow
    If mRow = 0 Then Win32.CallWindowProcW NativeProc, Handle, &H153, -1, h: Exit Sub
    Win32.CallWindowProcW NativeProc, Handle, &H153, -1, h                 ' CB_SETITEMHEIGHT: the closed one's, the list's
    Win32.CallWindowProcW NativeProc, Handle, &H153, 0, h
End Sub

Friend Property Get FixedHeight() As Boolean
    FixedHeight = mKind <> 1
End Property

Friend Sub LooksChanged()
    If Handle = 0 Then Exit Sub
    PutLooks
    RowsAgain
    PlaceChanged
End Sub

' For Windows the height of one that drops is that of its open list too: 8 items.
Friend Sub PlaceChanged()
    Dim h As Long, row As Long, n As Long
    If Handle = 0 Then Exit Sub
    h = Win32.CallWindowProcW(NativeProc, Handle, &H154, -1, 0) + 6                        ' CB_GETITEMHEIGHT
    row = Win32.CallWindowProcW(NativeProc, Handle, &H154, 0, 0)
    If mKind <> 1 Then
        PutWindow h + 8 * row + 2
        ReadSize h
        Exit Sub
    Else
        ' the list under the text has whole items
        n = ToPixels(TwipsHeight)
        If n >= h + 4 + row And row > 0 And (Win32.GetWindowLongPtrW(Handle, -16) And 1024) = 0 Then n = h + 4 + ((n - h - 4) \ row) * row
        PutWindow n
    End If
    ReadSize
End Sub

Friend Function PartProc(ByVal hWnd As LongLong) As LongLong
    If hWnd = mEdit Then PartProc = mEditProc
    If hWnd = mList Then PartProc = mListProc
End Function

Friend Function HasFocus() As Boolean
    Dim h As LongLong
    h = Win32.GetFocus()
    HasFocus = h <> 0 And (h = Handle Or h = mEdit)
End Function

' The messages of a list box as those of a combo box.
Friend Function Ask(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    Ask = -1
    If Handle = 0 Then Exit Function
    Select Case Msg
    Case &H180: Msg = &H143
    Case &H181: Msg = &H14A
    Case &H182: Msg = &H144
    Case &H184: Msg = &H14B
    Case &H186: Msg = &H14E
    Case &H188: Msg = &H147
    Case &H189: Msg = &H148
    Case &H18A: Msg = &H149
    Case &H18B: Msg = &H146
    Case &H18E: Msg = &H15B
    Case &H197: Msg = &H15C
    Case &H199: Msg = &H150
    Case &H19A: Msg = &H151
    Case &H1A2: Msg = &H158
    Case Else: Exit Function
    End Select
    Ask = Win32.CallWindowProcW(NativeProc, Handle, Msg, W, L)
End Function

Friend Function IsDown() As Boolean
    If Handle <> 0 And mKind <> 1 Then IsDown = Win32.CallWindowProcW(NativeProc, Handle, &H157, 0, 0) <> 0      ' CB_GETDROPPEDSTATE
End Function

' Enter and Esc close an open list.
Friend Function KeepsKey(ByVal Key As Long) As Boolean
    If Key = 13 Or Key = 27 Then KeepsKey = IsDown()
End Function

' ---------------------------------------------------------------- what the user does

Friend Sub RaiseDropDown()
End Sub

Friend Sub RaiseChange()
End Sub

' The user changed the text: no item is the chosen one.
Friend Sub TextTyped()
    Win32.CallWindowProcW mListProc, mList, &H186, -1, 0                   ' (CB_SETCURSEL would empty the text)
    RaiseChange
End Sub

Friend Sub Notify(ByVal Code As Long)
    Select Case Code
    Case 1: If Not IsLocked Then WasPicked                                 ' CBN_SELCHANGE
    Case 2: If IsBusy Then mTwice = True Else RaiseDblClick                ' CBN_DBLCLK
    Case 5: If IsBusy Then mTyped = True                                   ' CBN_EDITCHANGE
    Case 7                                                                 ' CBN_DROPDOWN
        mFrom = Current(): mGiveUp = False: mOpened = True
        If mEdit <> 0 And IsLocked Then mWas = EditText()
        RaiseDropDown
    Case 10: mGiveUp = True                                                ' CBN_SELENDCANCEL
    Case 8                                                                 ' CBN_CLOSEUP
        If mGiveUp Or IsLocked Then GivenUp mFrom
        If Not IsBusy Then Settled
    End Select
End Sub

' The list closed without a choice; Was is what was chosen before.
Friend Sub GivenUp(ByVal Was As Long)
    If Not IsLocked Then Exit Sub
    If Current() <> Was Then MakeCurrent Was
    If mEdit <> 0 Then If EditText() <> mWas Then Win32.SetWindowTextW mEdit, StrPtr(mWas & "")
End Sub

Friend Function EditText() As String
    Dim n As LongLong, s As LongLong
    n = Win32.GetWindowTextLengthW(mEdit)
    If n = 0 Then Exit Function
    s = StrAlloc(n * 2)
    n = Win32.GetWindowTextW(mEdit, s, n + 1)
    EditText = Strings.Left$(StrTake(s), n)
End Function

' After what the user did.
Friend Sub Settled()
    If mOpened Then mOpened = False: ForgetScroll
    If mTyped Then mTyped = False: TextTyped
    If Handle = 0 Then Exit Sub
    If mTwice Then mTwice = False: RaiseDblClick
    If Handle <> 0 Then AllSettled
End Sub

Friend Sub AllSettled()
End Sub

' A key that would choose an item, while the program does not let the user.
Private Function LockedKey(ByVal Msg As Long, ByVal Key As LongLong) As Boolean
    If Not IsLocked Then Exit Function
    If Msg = 256 Then
        If Key = 33 Or Key = 34 Or Key = 38 Or Key = 40 Then LockedKey = True
        If mKind = 3 And Key >= 33 And Key <= 40 Then LockedKey = True
    ElseIf Msg = 258 Then
        LockedKey = mKind = 3 And Key <> 13 And Key <> 27
    End If
End Function

' The mouse goes down on it: False when Validate of another one stops it.
Private Function MayPress() As Boolean
    Dim f As Form
    Set f = FormOf()
    If Not f Is Nothing Then MayPress = f.MayLeave(Me)
End Function

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    OnMessage = DropMessage(Handle, NativeProc, Msg, W, L, Result)
End Function

Friend Function PartMessage(ByVal hWnd As LongLong, ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    If hWnd = mEdit Then
        PartMessage = DropMessage(hWnd, mEditProc, Msg, W, L, Result)
    Else
        Select Case Msg
        Case 512 To 515, 522, 275 To 277
            If IsLocked And (Msg = 513 Or Msg = 515) And mKind = 1 Then PartMessage = True: Exit Function
            If mKind = 1 And Msg = 513 Then If Not MayPress() Then PartMessage = True: Exit Function
            If IsLocked And Msg = 514 And mKind <> 1 Then If OnList(L) Then Win32.SendMessageW Handle, &H14F, 0, 0: PartMessage = True: Exit Function    ' CB_SHOWDROPDOWN
            Result = Native(hWnd, mListProc, Msg, W, L)
            PartMessage = True
        End Select
    End If
End Function

Private Function OnList(ByVal L As LongLong) As Boolean
    Dim r(0 To 3) As Long, x As Long, y As Long
    Win32.GetClientRect mList, VarPtr(r(0))
    x = PlaceIn(L, 0): y = PlaceIn(L, 16)
    OnList = x >= 0 And y >= 0 And x < r(2) And y < r(3)
End Function

' Cut, Copy, Paste, Undo: True when the program does not want it.
Friend Function Refused(ByVal Msg As Long) As Boolean
End Function

' A message to the box itself or to its text.
Private Function DropMessage(ByVal hWnd As LongLong, ByVal Proc As LongLong, ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim f As Form
    Select Case Msg
    Case 256 To 261                                ' keys (Windows also makes some from the wheel: those are none for the program)
        If Not IsBusy Then
            If SharedMessage(Msg, W, L, Result) Then DropMessage = True: Exit Function
        End If
        If IsLocked And Msg = 256 And KeepsKey(W) Then
            Win32.SendMessageW Handle, &H14F, 0, 0      ' (Windows' text part does not when it is read-only)
        ElseIf Not LockedKey(Msg, W) Then
            Result = Native(hWnd, Proc, Msg, W, L)
        End If
        DropMessage = True
    Case 512 To 521
        TipMouse hWnd, ObjPtr(Me), TipText, Msg, W, L
        If Msg = 513 Or Msg = 516 Or Msg = 519 Then If Not MayPress() Then DropMessage = True: Exit Function
        Result = Native(hWnd, Proc, Msg, W, L)
        DropMessage = True
    Case 522
        If Not IsLocked Or IsDown() Then Result = Native(hWnd, Proc, Msg, W, L)
        DropMessage = True
    Case 7                                         ' WM_SETFOCUS
        Set f = FormOf()
        If Not f Is Nothing Then f.FocusOn Me
        FocusCame Handle
    Case 199                                       ' EM_UNDO
        If hWnd = mEdit Then DropMessage = Refused(Msg)
    Case 768 To 772                                ' WM_CUT, WM_COPY, WM_PASTE, WM_CLEAR, WM_UNDO
        If hWnd = mEdit And Not mCutting Then If Refused(Msg) Then DropMessage = True: Exit Function
        mCutting = (Msg = 768)                     ' (Windows' own copies by WM_COPY then: that is no Copy that the user asks for)
        If hWnd = mEdit Then Result = Native(hWnd, Proc, Msg, W, L): DropMessage = True
        mCutting = False
    Case Else
        DropMessage = SharedMessage(Msg, W, L, Result)
    End Select
End Function
