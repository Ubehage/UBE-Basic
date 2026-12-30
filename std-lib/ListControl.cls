VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ListControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What the lists share (vb6-lang/21-controls-a.md "ListBox", "ComboBox"; 22-controls-b.md for drives, folders and files). Windows' own list
' holds the items, so a program may also send it messages itself. Messages are those of a list box (LB_...): a combo box has others.
Option Explicit
Inherits Control

Public Event Scroll()

Private mDepth As Long            ' inside Windows' handling of something that the user did
Private mPicked As Boolean        ' the user chose an item meanwhile: Click is to come
Private mTop As Long              ' TopIndex before that
Private mNew As Long              ' NewIndex
Private mFirst As LongLong        ' the items in the .frm, and their ItemData: addresses, 0 for none (compiler/FormFile.cls)
Private mFirstData As LongLong

Friend Sub ResetList()
    ResetShared vbWindowText, vbWindowBackground
    mNew = -1: mFirst = 0: mFirstData = 0
End Sub

Friend Property Get ColorsFollow() As Boolean
End Property

' ---------------------------------------------------------------- Windows' list

Friend Function Ask(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    If Handle = 0 Then Ask = -1 Else Ask = Win32.CallWindowProcW(NativeProc, Handle, Msg, W, L)
End Function

Friend Function CountNow() As Long
    CountNow = Ask(&H18B, 0, 0)                    ' LB_GETCOUNT
    If CountNow < 0 Then CountNow = 0
End Function

Friend Function TopNow() As Long
    If CountNow() > 0 Then TopNow = Ask(&H18E, 0, 0)     ' LB_GETTOPINDEX
End Function

' The chosen item, or in a list where several can be chosen the one with the focus; -1 for none.
Friend Function Current() As Long
    Current = Ask(&H188, 0, 0)                     ' LB_GETCURSEL
End Function

Friend Sub MakeCurrent(ByVal At As Long)
    Ask &H186, At, 0                               ' LB_SETCURSEL
End Sub

Friend Function ItemText(ByVal At As Long) As String
    Dim n As LongLong, s As LongLong
    If At < 0 Or At >= CountNow() Then Exit Function
    n = Ask(&H18A, At, 0)                          ' LB_GETTEXTLEN
    If n <= 0 Then Exit Function
    s = StrAlloc(n * 2)
    Ask &H189, At, s                               ' LB_GETTEXT
    ItemText = StrTake(s)
End Function

' At -1: at the end, or where its order puts it.
Friend Function PutItem(ByVal NewItem As String, ByVal At As Long) As Long
    If At < 0 Then PutItem = Ask(&H180, 0, StrPtr(NewItem & "")) Else PutItem = Ask(&H181, At, StrPtr(NewItem & ""))    ' LB_ADDSTRING, LB_INSERTSTRING
    If PutItem < 0 Then RaiseNumber 7
End Function

Friend Function FindItem(ByVal What As String) As Long
    FindItem = Ask(&H1A2, -1, StrPtr(What & ""))   ' LB_FINDSTRINGEXACT
End Function

' ---------------------------------------------------------------- what the user does

Friend Property Get IsBusy() As Boolean
    IsBusy = mDepth > 0
End Property

' Windows does what a message to a window of this control means. What the program hears of it comes after that: Click, then Scroll.
Friend Function Native(ByVal hWnd As LongLong, ByVal Proc As LongLong, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    Dim was As Long
    If mDepth > 0 Then Native = Win32.CallWindowProcW(Proc, hWnd, Msg, W, L): Exit Function
    mTop = TopNow(): was = Current()
    mPicked = False
    mDepth = 1
    Native = Win32.CallWindowProcW(Proc, hWnd, Msg, W, L)
    mDepth = 0
    If Handle = 0 Then Exit Function
    If Current() <> was Then CurrentMoved was
    If mPicked Then mPicked = False: Picked
    If Handle = 0 Then Exit Function
    Settled
    If Handle = 0 Then Exit Function
    If TopNow() <> mTop Then RaiseScroll
End Function

' What scrolled until now is no Scroll.
Friend Sub ForgetScroll()
    mTop = TopNow()
End Sub

' Windows says that the user chose an item.
Friend Sub WasPicked()
    If mDepth > 0 Then mPicked = True Else Picked
End Sub

Friend Sub Picked()
    RaiseClick
End Sub

' What else came of it.
Friend Sub Settled()
End Sub

' Another item is the chosen one than Was.
Friend Sub CurrentMoved(ByVal Was As Long)
End Sub

Friend Sub RaiseScroll()
    RaiseEvent Scroll
End Sub

' ---------------------------------------------------------------- drawing

' The ground of an item, and its text (at X; R: left, top, right, bottom), as Windows draws them. Tabs: a text with tabs, at the top.
Friend Sub DrawItem(ByVal Dc As LongLong, R() As Long, ByVal X As Long, ByVal Shown As String, ByVal Lit As Boolean, ByVal Tabs As Boolean)
    Dim t(0 To 3) As Long, brush As LongLong, size As LongLong, old As LongLong, down As Long
    If Lit And Not IsOn And StylesOn(Handle) Then
        brush = Win32.CreateSolidBrush(Between(RealColor(OwnBack), RealColor(OwnFore), 40))
        Win32.FillRect Dc, VarPtr(R(0)), brush
        Win32.DeleteObject brush
        Win32.SetTextColor Dc, DimText(RealColor(OwnFore), RealColor(OwnBack))
    ElseIf Lit Then
        brush = Win32.CreateSolidBrush(Win32.GetSysColor(13))                              ' COLOR_HIGHLIGHT
        Win32.FillRect Dc, VarPtr(R(0)), brush
        Win32.DeleteObject brush
        Win32.SetTextColor Dc, Win32.GetSysColor(IIf(IsOn, 14, 17))                        ' COLOR_HIGHLIGHTTEXT, COLOR_GRAYTEXT
    Else
        Win32.FillRect Dc, VarPtr(R(0)), BackBrush()
        If IsOn Then Win32.SetTextColor Dc, RealColor(OwnFore) Else Win32.SetTextColor Dc, DimText(RealColor(OwnFore), RealColor(OwnBack))
    End If
    If Shown = "" Then Exit Sub
    old = Win32.SelectObject(Dc, OwnFont.Handle())
    Win32.SetBkMode Dc, 1                                                                  ' TRANSPARENT
    Win32.GetTextExtentPoint32W Dc, StrPtr("X"), 1, VarPtr(size)
    If Not Tabs Then down = (R(3) - R(1) - size \ 4294967296^) \ 2
    t(0) = X: t(1) = R(1) + down: t(2) = R(2): t(3) = R(3)
    If OwnRight Then t(0) = R(0): t(2) = R(2) - (X - R(0))
    ' DT_NOPREFIX, and DT_EXPANDTABS or DT_SINGLELINE with DT_END_ELLIPSIS; DT_RTLREADING with DT_RIGHT
    Win32.DrawTextW Dc, StrPtr(Shown), Len(Shown), VarPtr(t(0)), &H800 Or IIf(Tabs, &H40, &H8020&) Or IIf(OwnRight, &H20002, 0)
    Win32.SelectObject Dc, old
End Sub

Friend Sub DrawFocus(ByVal Dc As LongLong, R() As Long)
    Win32.SetTextColor Dc, 0
    Win32.SetBkColor Dc, vbWhite
    Win32.DrawFocusRect Dc, VarPtr(R(0))
End Sub

' ---------------------------------------------------------------- the .frm

' What a .frm says of List and ItemData.
Friend Sub FirstItems(ByVal Address As LongLong)
    mFirst = Address
End Sub

Friend Sub FirstData(ByVal Address As LongLong)
    mFirstData = Address
End Sub

' They go into the new window's list; the numbers count in its order.
Friend Sub TakeFirst()
    Dim t() As String, i As Long
    If mFirst <> 0 Then
        t = FrxTexts(mFirst)
        For i = 0 To UBound(t)
            PutItem t(i), -1
        Next
    End If
    If mFirstData <> 0 Then
        t = FrxTexts(mFirstData)
        For i = 0 To UBound(t)
            If i < CountNow() Then Ask &H19A, i, CLngLng(Val(t(i)))
        Next
    End If
End Sub

' A count in two bytes, two more, then each text with its length in two bytes. (Address has the length of all first.)
Private Function FrxTexts(ByVal Address As LongLong) As String()
    Dim t() As String, b() As Byte, n As Long, i As Long, k As Long, p As LongLong
    p = Address + 8
    n = MemInteger(p) And 65535
    If n = 0 Then FrxTexts = Split(""): Exit Function
    ReDim t(0 To n - 1)
    p = p + 4
    For i = 0 To n - 1
        k = MemInteger(p) And 65535
        If k > 0 Then
            ReDim b(0 To k - 1)
            MemCopy VarPtr(b(0)), p + 2, k
            t(i) = LettersOf(b)
        End If
        p = p + 2 + k
    Next
    FrxTexts = t
End Function

' ---------------------------------------------------------------- the members

Public Property Get ListCount() As Long
    Ready
    ListCount = CountNow()
End Property

Public Property Get ListIndex() As Long
    Ready
    ListIndex = Current()
End Property

Public Property Let ListIndex(ByVal NewIndex As Long)
    Dim was As Long
    Ready
    If NewIndex < -1 Or NewIndex >= CountNow() Then RaiseNumber 380
    was = Current()
    If NewIndex = was Then Exit Property
    MakeCurrent NewIndex
    CurrentMoved was
    Picked
End Property

Public Property Get TopIndex() As Long
    Ready
    TopIndex = TopNow()
End Property

Public Property Let TopIndex(ByVal NewTop As Long)
    Dim was As Long
    Ready
    If NewTop < 0 Or NewTop >= CountNow() Then RaiseNumber 380
    was = TopNow()
    Ask &H197, NewTop, 0                           ' LB_SETTOPINDEX
    If TopNow() <> was Then RaiseScroll
End Property

Public Property Get NewIndex() As Long
    Ready
    NewIndex = mNew
End Property

Public Sub AddItem(ByVal Item As String, Optional Index As Variant)
    Dim i As Long
    Ready
    i = -1
    If Not IsMissing(Index) Then
        i = Index
        If i < 0 Or i > CountNow() Then RaiseNumber 5
    End If
    mNew = PutItem(Item, i)
End Sub

Public Sub RemoveItem(ByVal Index As Long)
    Ready
    If Index < 0 Or Index >= CountNow() Then RaiseNumber 5
    Ask &H182, Index, 0                            ' LB_DELETESTRING
    mNew = -1
End Sub

Public Sub Clear()
    Ready
    Ask &H184, 0, 0                                ' LB_RESETCONTENT
    mNew = -1
End Sub

Public Property Get ItemData(ByVal Index As Long) As LongPtr
    Ready
    If Index < 0 Or Index >= CountNow() Then RaiseNumber 381
    ItemData = Ask(&H199, Index, 0)                ' LB_GETITEMDATA
End Property

Public Property Let ItemData(ByVal Index As Long, ByVal NewData As LongPtr)
    Ready
    If Index < 0 Or Index >= CountNow() Then RaiseNumber 381
    Ask &H19A, Index, NewData                      ' LB_SETITEMDATA
End Property

' List(At) = NewItem: At the count appends. The item stays what it was otherwise: its number, whether it is chosen.
Friend Sub ReplaceItem(ByVal At As Long, ByVal NewItem As String)
    Dim data As LongLong, now As Long, top As Long, chosen As Boolean, k As Long
    If At < 0 Or At > CountNow() Then RaiseNumber 381
    If At = CountNow() Then mNew = PutItem(NewItem, At): Exit Sub
    data = Ask(&H199, At, 0)
    now = Current(): top = TopNow(): chosen = IsChosen(At)
    Win32.SendMessageW Handle, 11, 0, 0            ' WM_SETREDRAW
    Ask &H182, At, 0
    k = PutItem(NewItem, At)
    Ask &H19A, At, data
    If chosen Then Choose1 At, True
    If Current() <> now Then MakeCurrent now
    Ask &H197, top, 0
    Win32.SendMessageW Handle, 11, 1, 0
    Win32.InvalidateRect Handle, 0, 1
End Sub

' Whether an item is chosen, where several can be; and choosing it.
Friend Function IsChosen(ByVal At As Long) As Boolean
End Function

Friend Sub Choose1(ByVal At As Long, ByVal Yes As Boolean)
End Sub
