VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ListBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "IntegralHeight MultiSelect Sorted Style"
' VB6's ListBox (vb6-lang/21-controls-a.md "ListBox"). With Style 1 each item has a check box: UBE draws the items and does what the
' mouse means, and Selected is whether an item is checked.
Option Explicit
Inherits BoxList
Shows DataSource DataField DataMember DataChanged DataFormat

Private Const BOX_WIDE As Long = 15      ' the check box and the room around it
Private Const BOX_END As Long = 13       ' where the box ends

Public Event ItemCheck(Item As Long)

Private mStyle As Long
Private mSorted As Boolean
Private mWhole As Boolean         ' IntegralHeight
Private mTrack As Boolean         ' Style 1: the mouse went down on an item
Private mToggled As Boolean       ' and that changed its check
Private mClicks As Boolean        ' its going up is a Click

Friend Sub Reset()
    ResetBox
    mStyle = 0: mSorted = False: mWhole = True: mTrack = False: mToggled = False
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As ListBox
    CopyControl Other
    Set o = Other
    mStyle = o.Style: mSorted = o.Sorted: mWhole = o.IntegralHeight: SelectKind = o.MultiSelect: ColumnsNow = o.Columns
End Sub

Friend Sub Build()
    If mStyle = 1 Then SelectKind = 0
    MakeBox IIf(mSorted, 2, 0) Or IIf(mWhole, 0, 256) Or IIf(mStyle = 1, 8, 0), mStyle = 1     ' LBS_SORT, LBS_NOINTEGRALHEIGHT, LBS_MULTIPLESEL
    TakeFirst
End Sub

Friend Property Get BoundValue() As Variant
    BoundValue = ItemText(Current())
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
    Text = TextOfField(NewValue)
End Property

Friend Property Get ClickAlters() As Boolean
    ClickAlters = True
End Property

Friend Property Get IsMulti() As Boolean
    IsMulti = SelectKind > 0 Or mStyle = 1
End Property

Friend Property Get LeastRow() As Long
    LeastRow = 13
End Property

Friend Sub CurrentMoved(ByVal Was As Long)
    If mStyle = 0 Then Exit Sub
    ItemAgain Was
    ItemAgain Current()
End Sub

' ---------------------------------------------------------------- Style 1

Friend Sub DrawFace(ByVal Dc As LongLong, ByVal State As Long, ByVal Item As Long, ByVal Place As LongLong)
    Dim r(0 To 3) As Long, b(0 To 3) As Long, i As Long, brush As LongLong, left As Long
    If Item < 0 Then Exit Sub
    MemCopy VarPtr(r(0)), Place, 16
    left = r(0)                                                                            ' of the box
    If OwnRight Then left = r(2) - BOX_WIDE
    b(0) = left: b(1) = r(1): b(2) = left + BOX_WIDE: b(3) = r(3)
    Win32.FillRect Dc, VarPtr(b(0)), BackBrush()
    If StylesOn(Handle) Then
        i = StyledMark(Handle, Dc, 3)
        If i > r(3) - r(1) Then i = r(3) - r(1)
        b(0) = left + 1: b(1) = r(1) + (r(3) - r(1) - i) \ 2: b(2) = b(0) + i: b(3) = b(1) + i
        DrawStyled Handle, Dc, "Button", 3, IIf((State And 1) <> 0, 5, 1) + IIf(IsOn, 0, 3), VarPtr(b(0))
        State = State And Not 1
    Else
    b(0) = left + 2: b(1) = r(1) + (r(3) - r(1) - 11) \ 2: b(2) = b(0) + 11: b(3) = b(1) + 11
    Fill Dc, b, Win32.GetSysColor(IIf(IsOn, 5, 15))                                        ' COLOR_WINDOW, COLOR_BTNFACE
    brush = Win32.CreateSolidBrush(Win32.GetSysColor(16))                                  ' COLOR_BTNSHADOW
    Win32.FrameRect Dc, VarPtr(b(0)), brush
    Win32.DeleteObject brush
    End If
    If (State And 1) <> 0 Then
        For i = 2 To 8
            b(0) = left + 2 + i: b(2) = b(0) + 1
            b(1) = r(1) + (r(3) - r(1) - 11) \ 2 + IIf(i < 5, i + 2, 10 - i): b(3) = b(1) + 3
            Fill Dc, b, IIf(IsOn, Win32.GetSysColor(8), Win32.GetSysColor(16))             ' COLOR_WINDOWTEXT
        Next
    End If
    If OwnRight Then r(2) = left Else r(0) = r(0) + BOX_WIDE
    DrawItem Dc, r, r(0) + 1, ItemText(Item), Item = Current(), True
    If (State And 16) <> 0 And Item = Current() Then DrawFocus Dc, r
End Sub

Private Sub Fill(ByVal Dc As LongLong, R() As Long, ByVal Color As Long)
    Dim brush As LongLong
    brush = Win32.CreateSolidBrush(Color)
    Win32.FillRect Dc, VarPtr(R(0)), brush
    Win32.DeleteObject brush
End Sub

Private Sub Toggle(ByVal At As Long)
    Choose1 At, Not IsChosen(At)
    ItemAgain At
    RaiseEvent ItemCheck(At)
End Sub

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim i As Long, was As Long, x As Long, up As Boolean
    If mStyle = 0 Then OnMessage = ListMessage(Msg, W, L, Result): Exit Function
    Select Case Msg
    Case 513, 515                                  ' on the box, or on the item that is the current one: its check changes
        i = ItemAt(L)
        If i < 0 Then Msg = 513
        OnMessage = True
        If NativeMessage(Msg, W, L, Result) Then Exit Function
        Win32.SetFocus Handle
        Win32.SetCapture Handle
        mTrack = i >= 0
        mClicks = (Msg = 513)
        If i < 0 Then Exit Function
        was = Current()
        x = PlaceIn(L, 0)
        If OwnRight Then x = ClientWide() - 1 - x
        If ColumnsNow > 0 Then x = x Mod (ClientWide() \ ColumnsNow)
        If i <> was Then MakeCurrent i: CurrentMoved was
        ' (a double click is one change)
        If (x < BOX_END Or i = was) And Not (Msg = 515 And mToggled) Then mToggled = True: Toggle i Else mToggled = False
    Case 512
        OnMessage = True
        If NativeMessage(Msg, W, L, Result) Or Not mTrack Then Exit Function
        i = ItemAt(L)
        was = Current()
        If i >= 0 And i <> was Then MakeCurrent i: CurrentMoved was
    Case 514
        OnMessage = True
        up = LeftUp()
        Win32.ReleaseCapture
        If mTrack Then mTrack = False: If mClicks Then RaiseClick
        If up And Handle <> 0 Then UpAfter W, L, Result
    Case 256
        If W <> 32 Then OnMessage = ListMessage(Msg, W, L, Result): Exit Function
        OnMessage = True
        If NativeMessage(Msg, W, L, Result) Then Exit Function
        i = Current()
        If W <> 32 Or i < 0 Then Exit Function
        Toggle i
        If Handle <> 0 Then RaiseClick
    Case Else
        OnMessage = ListMessage(Msg, W, L, Result)
    End Select
End Function

Private Function ClientWide() As Long
    Dim r(0 To 3) As Long
    Win32.GetClientRect Handle, VarPtr(r(0))
    ClientWide = r(2)
    If ClientWide < ColumnsNow Then ClientWide = ColumnsNow
End Function

' ---------------------------------------------------------------- the members

Public Property Get Text() As String
Attribute Text.VB_UserMemId = 0
    Ready
    Text = ItemText(Current())
End Property

' The item with that text becomes the current one; without one, none.
Public Property Let Text(ByVal NewText As String)
    Ready
    ListIndex = FindItem(NewText)
End Property

Public Property Get List(ByVal Index As Long) As String
    Ready
    List = ItemText(Index)
End Property

Public Property Let List(ByVal Index As Long, ByVal NewItem As String)
    Ready
    ReplaceItem Index, NewItem
End Property

Public Property Get Selected(ByVal Index As Long) As Boolean
    Ready
    If Index < 0 Or Index >= CountNow() Then RaiseNumber 381
    Selected = IsChosen(Index)
End Property

Public Property Let Selected(ByVal Index As Long, ByVal NewSelected As Boolean)
    Dim was As Long
    Ready
    If Index < 0 Or Index >= CountNow() Then RaiseNumber 381
    If IsChosen(Index) = NewSelected Then Exit Property
    was = Current()
    If mStyle = 1 Then Toggle Index Else Choose1 Index, NewSelected
    If Handle = 0 Then Exit Property
    CurrentMoved was
    RaiseClick
End Property

Public Property Get SelCount() As Long
    Ready
    If IsMulti Then SelCount = Ask(&H190, 0, 0) Else SelCount = IIf(Current() >= 0, 1, 0)  ' LB_GETSELCOUNT
End Property

Public Property Get MultiSelect() As Integer
    Ready
    MultiSelect = SelectKind
End Property

Friend Property Let MultiSelect(ByVal NewKind As Integer)
    SelectKind = NewKind
End Property

' 0: one column, that scrolls down; else so many beside each other, that scroll sideways. A program cannot change the one into the other.
Public Property Get Columns() As Integer
    Ready
    Columns = ColumnsNow
End Property

Public Property Let Columns(ByVal NewColumns As Integer)
    Ready
    If NewColumns < 0 Then RaiseNumber 380
    If Not IsRaw And (NewColumns = 0 Or ColumnsNow = 0) Then RaiseNumber 380
    ColumnsNow = NewColumns
    ColumnsAgain
End Property

Public Property Get Style() As Integer
    Ready
    Style = mStyle
End Property

Friend Property Let Style(ByVal NewStyle As Integer)
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mStyle = NewStyle
End Property

Public Property Get Sorted() As Boolean
    Ready
    Sorted = mSorted
End Property

Friend Property Let Sorted(ByVal NewSorted As Boolean)
    mSorted = NewSorted
End Property

Public Property Get IntegralHeight() As Boolean
    Ready
    IntegralHeight = mWhole
End Property

Friend Property Let IntegralHeight(ByVal NewWhole As Boolean)
    mWhole = NewWhole
End Property
