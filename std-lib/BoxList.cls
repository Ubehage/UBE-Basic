VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BoxList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What ListBox, DirListBox and FileListBox share: Windows' list box.
Option Explicit
Inherits ListControl

Private mMulti As Long            ' MultiSelect
Private mColumns As Long
Private mRowHigh As Long          ' how high an item is that UBE draws; 0: Windows draws them

Friend Property Get SelectKind() As Long
    SelectKind = mMulti
End Property

Friend Property Let SelectKind(ByVal NewKind As Long)
    If NewKind < 0 Or NewKind > 2 Then RaiseNumber 380
    mMulti = NewKind
End Property

Friend Property Get ColumnsNow() As Long
    ColumnsNow = mColumns
End Property

Friend Property Let ColumnsNow(ByVal NewColumns As Long)
    mColumns = NewColumns
End Property

Friend Sub ResetBox()
    ResetList
    mMulti = 0: mColumns = 0: mRowHigh = 0
End Sub

' Draws: UBE draws the items, that are as high as the text and 2 pixels more, or Least.
Friend Property Get SideStyles() As Long
    SideStyles = &H7000
End Property

Friend Sub MakeBox(ByVal Style As Long, ByVal Draws As Boolean)
    Dim ex As Long
    Style = Style Or &H10081                                                               ' WS_TABSTOP, LBS_NOTIFY, LBS_USETABSTOPS
    If mColumns > 0 Then Style = Style Or &H100200 Else Style = Style Or &H200000          ' WS_HSCROLL, LBS_MULTICOLUMN; WS_VSCROLL
    If mMulti = 1 Then Style = Style Or 8                                                  ' LBS_MULTIPLESEL
    If mMulti = 2 Then Style = Style Or &H800                                              ' LBS_EXTENDEDSEL
    If Draws Then Style = Style Or &H50: mRowHigh = 1                                      ' LBS_OWNERDRAWFIXED, LBS_HASSTRINGS
    If OwnAppearance = 1 Then ex = 512 Else Style = Style Or &H800000                      ' WS_EX_CLIENTEDGE, WS_BORDER (a FileListBox has both)
    If ex <> 0 And StylesOn(0) Then Style = Style And Not &H800000                         ' (one line is enough with today's look)
    MakeNative Win32.ListClass(), Style, ex, ""
    RowsAgain
    PlaceChanged
End Sub

Friend Property Get LeastRow() As Long
End Property

' What the border takes from the height, at least.
Friend Property Get LeastEdge() As Long
End Property

Private Sub RowsAgain()
    Dim dc As LongLong, size As LongLong, old As LongLong, h As Long
    If mRowHigh = 0 Then Exit Sub
    dc = Win32.GetDC(Handle)
    old = Win32.SelectObject(dc, OwnFont.Handle())
    Win32.GetTextExtentPoint32W dc, StrPtr("X"), 1, VarPtr(size)
    Win32.SelectObject dc, old
    Win32.ReleaseDC Handle, dc
    h = size \ 4294967296^ + 2
    If h < LeastRow Then h = LeastRow
    mRowHigh = h
    Ask &H1A0, 0, h                                                                        ' LB_SETITEMHEIGHT
End Sub

Friend Sub LooksChanged()
    If Handle = 0 Then Exit Sub
    PutLooks
    RowsAgain
    PlaceChanged
End Sub

' (Windows makes the height that of whole items.)
Friend Sub PlaceChanged()
    If Handle = 0 Then Exit Sub
    PutWindow WholeRows()
    ReadSize
    ColumnsAgain
End Sub

' Its height in pixels; of items that UBE draws as many as fit wholly. (Windows' own are counted by Windows.)
Private Function WholeRows() As Long
    Dim r(0 To 3) As Long, edge As Long, n As Long
    WholeRows = ToPixels(TwipsHeight)
    If mRowHigh = 0 Then Exit Function
    If LeastEdge = 0 And (Win32.GetWindowLongPtrW(Handle, -16) And 256) <> 0 Then Exit Function      ' LBS_NOINTEGRALHEIGHT
    Win32.GetWindowRect Handle, VarPtr(r(0))
    edge = r(3) - r(1)
    Win32.GetClientRect Handle, VarPtr(r(0))
    edge = edge - r(3)
    If edge < LeastEdge Then edge = LeastEdge
    n = (WholeRows - edge) \ mRowHigh
    If n > 0 Then WholeRows = edge + n * mRowHigh
End Function

Friend Sub SideTurned()
    TurnWindow
    ColumnsAgain                                                                           ' (its bar goes to the other end)
End Sub

Friend Sub ColumnsAgain()
    Dim r(0 To 3) As Long
    If mColumns = 0 Or Handle = 0 Then Exit Sub
    Win32.GetClientRect Handle, VarPtr(r(0))
    Ask &H195, r(2) \ mColumns, 0                                                          ' LB_SETCOLUMNWIDTH
End Sub

Friend Sub AppearanceChanged()
    If Handle = 0 Then Exit Sub
    Win32.SetWindowLongPtrW Handle, -20, IIf(OwnAppearance = 1, 512, 0) Or SideNow()
    Win32.SetWindowLongPtrW Handle, -16, (Win32.GetWindowLongPtrW(Handle, -16) And Not &H800000) Or IIf(OwnAppearance = 1, 0, &H800000)
    Win32.SetWindowPos Handle, 0, 0, 0, 0, 0, 55                                           ' SWP_FRAMECHANGED and nothing else
End Sub

' The item at a place (lParam of a mouse message), -1 for none.
Friend Function ItemAt(ByVal L As LongLong) As Long
    Dim r(0 To 3) As Long, x As Long, y As Long, h As Long, i As Long
    ItemAt = -1
    x = PlaceIn(L, 0): y = PlaceIn(L, 16)
    Win32.GetClientRect Handle, VarPtr(r(0))
    If x < 0 Or y < 0 Or x >= r(2) Or y >= r(3) Then Exit Function
    h = Ask(&H1A1, 0, 0)                                                                   ' LB_GETITEMHEIGHT
    If h <= 0 Then Exit Function
    i = TopNow() + y \ h
    If mColumns > 0 Then
        If OwnRight Then x = r(2) - 1 - x
        If y \ h >= r(3) \ h Or r(2) < mColumns Then Exit Function
        i = i + (x \ (r(2) \ mColumns)) * (r(3) \ h)
    End If
    If i < CountNow() Then ItemAt = i
End Function

Friend Sub ItemAgain(ByVal At As Long)
    Dim r(0 To 3) As Long
    If At < 0 Or At >= CountNow() Then Exit Sub
    Ask &H198, At, VarPtr(r(0))                                                            ' LB_GETITEMRECT
    Win32.InvalidateRect Handle, VarPtr(r(0)), 0
End Sub

' ---------------------------------------------------------------- several chosen

Friend Property Get IsMulti() As Boolean
    IsMulti = mMulti > 0
End Property

Friend Function Current() As Long
    If Not IsMulti Then Current = Ask(&H188, 0, 0): Exit Function
    Current = -1
    If CountNow() > 0 Then Current = Ask(&H19F, 0, 0)                                      ' LB_GETCARETINDEX
End Function

Friend Sub MakeCurrent(ByVal At As Long)
    If IsMulti Then Ask &H19E, At, 0 Else Ask &H186, At, 0                                 ' LB_SETCARETINDEX, LB_SETCURSEL
End Sub

Friend Function IsChosen(ByVal At As Long) As Boolean
    IsChosen = Ask(&H187, At, 0) > 0                                                       ' LB_GETSEL
End Function

Friend Sub Choose1(ByVal At As Long, ByVal Yes As Boolean)
    If IsMulti Then
        Ask &H185, -CLng(Yes), At                                                          ' LB_SETSEL
        If Yes Then Ask &H19E, At, 0
    ElseIf Yes Then
        Ask &H186, At, 0
    ElseIf Current() = At Then
        Ask &H186, -1, 0
    End If
End Sub

Friend Property Get OleKind() As Long
    OleKind = 2
End Property

' The mouse is on an item that is chosen: all those are dragged.
Friend Sub OleItems(ByVal L As LongLong, ByRef Held As Variant)
    Dim i As Long, n As Long, t() As String
    i = ItemAt(L)
    If i < 0 Then Exit Sub
    If Not IsChosen(i) Then Exit Sub
    ReDim t(0 To CountNow() - 1)
    For i = 0 To CountNow() - 1
        If IsChosen(i) Then t(n) = ItemText(i): n = n + 1
    Next
    ReDim Preserve t(0 To n - 1)
    HoldItems t, Held
End Sub

' As one text, an item to a line.
Friend Sub HoldItems(Texts() As String, ByRef Held As Variant)
    Held = Join(Texts, vbCrLf)
End Sub

' ---------------------------------------------------------------- messages

Friend Sub Notify(ByVal Code As Long)
    If Code = 1 Then WasPicked                     ' LBN_SELCHANGE
End Sub

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    OnMessage = ListMessage(Msg, W, L, Result)
End Function

Friend Function ListMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim was As Boolean
    Select Case Msg
    Case 256, 258, 260, 275 To 277, 512 To 515, 522, 526     ' keys, WM_TIMER, WM_HSCROLL, WM_VSCROLL, the mouse
        If Msg = 515 Then If ItemAt(L) < 0 Then Msg = 513    ' twice on nothing is no double click
        If Msg = 514 Then
            was = LeftUp()
        ElseIf NativeMessage(Msg, W, L, Result) Then
            ListMessage = True
            Exit Function
        End If
        Result = Native(Handle, NativeProc, Msg, W, L)
        ' (Click comes before MouseUp)
        If was And Handle <> 0 Then UpAfter W, L, Result
        ListMessage = True
    Case Else
        ListMessage = NativeMessage(Msg, W, L, Result)
    End Select
End Function
