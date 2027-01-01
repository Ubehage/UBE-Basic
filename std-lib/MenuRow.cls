VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MenuRow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The titles of a menu bar or the items of one menu, in their order, and what Windows has of them: only the visible ones.
Option Explicit

Private mHandle As LongLong
Private mList() As LongLong       ' the addresses of the Menu objects
Private mCount As Long
Private mShown() As LongLong      ' those that Windows has, in its order; behind them may be others, as the windows of an MDI form
Private mShownCount As Long
Private mForm As LongLong         ' of a bar: its form's address

Public Sub Start(ByVal BarOf As LongLong)
    mForm = BarOf
    If mForm <> 0 Then mHandle = Win32.CreateMenu() Else mHandle = Win32.CreatePopupMenu()
    ReDim mList(0 To 7): ReDim mShown(0 To 7)
End Sub

Public Property Get Handle() As LongLong
    Handle = mHandle
End Property

Public Property Get Count() As Long
    Count = mCount
End Property

Public Function Item(ByVal I As Long) As Menu
    Set Item = ControlAt(mList(I))
End Function

' How many are visible.
Public Property Get Seen() As Long
    Dim i As Long, n As Long
    For i = 0 To mCount - 1
        If ControlAt(mList(i)).OwnShown Then n = n + 1
    Next
    Seen = n
End Property

' An element that Load makes stands after those of its array with a lower index, everything else at the end.
Public Sub Add(ByVal Item As Menu)
    Dim i As Long, at As Long, c As Control
    at = mCount
    If Item.ByCode Then
        For i = 0 To mCount - 1
            Set c = ControlAt(mList(i))
            If c.ElementIndex >= 0 And c.OwnName = Item.OwnName Then
                If c.ElementIndex < Item.ElementIndex Then at = i + 1 Else If at = mCount Then at = i
            End If
        Next
    End If
    If mCount > UBound(mList) Then ReDim Preserve mList(0 To mCount * 2)
    For i = mCount To at + 1 Step -1
        mList(i) = mList(i - 1)
    Next
    mList(at) = ObjPtr(Item)
    mCount = mCount + 1
End Sub

Public Sub Drop(ByVal Item As Menu)
    Dim i As Long, k As Long
    For i = 0 To mCount - 1
        If mList(i) <> ObjPtr(Item) Then mList(k) = mList(i): k = k + 1
    Next
    mCount = k
End Sub

' What Windows has is made anew. (The menus under the items stay as they are.)
Public Sub Fill()
    If mForm <> 0 Then FormObject(mForm).FreeBar
    Empty1
    Fit
End Sub

Private Sub Empty1()
    Do While mShownCount > 0
        TakeOut 0
    Loop
End Sub

' An item came or went, or is visible or not any more: Windows gets or loses that one only. The menu may be open: the others stay as they are then,
' with the one that is chosen and the menu under it.
Public Sub Fit()
    Dim i As Long, k As Long, n As Long, at As Long, c As Control
    If mForm <> 0 Then FormObject(mForm).FreeBar
    For i = 0 To mCount - 1
        at = i
        If mForm <> 0 Then If IsTurned(ControlAt(mList(0))) Then at = mCount - 1 - i
        Set c = ControlAt(mList(at))
        If c.OwnShown Then
            k = PlaceOf(mList(at))
            If k < 0 Then
                PutItem c, n, True
            Else
                Do While k > n: TakeOut n: k = k - 1: Loop
            End If
            n = n + 1
        End If
    Next
    Do While mShownCount > n: TakeOut n: Loop
End Sub

' Where Windows has the item at the address At, -1 when it has not.
Private Function PlaceOf(ByVal At As LongLong) As Long
    Dim i As Long
    PlaceOf = -1
    For i = 0 To mShownCount - 1
        If mShown(i) = At Then PlaceOf = i: Exit Function
    Next
End Function

Private Sub TakeOut(ByVal Place As Long)
    Dim i As Long
    Win32.RemoveMenu mHandle, Place, 1024                                 ' MF_BYPOSITION
    mShownCount = mShownCount - 1
    For i = Place To mShownCount - 1: mShown(i) = mShown(i + 1): Next
End Sub

' Item has another text or state.
Public Sub Change(ByVal Item As Menu)
    Dim k As Long
    If mForm <> 0 Then FormObject(mForm).FreeBar
    k = PlaceOf(ObjPtr(Item))
    If k >= 0 Then PutItem Item, k, False
End Sub

' A bar with RightToLeft has its items the other way round: the first one is outermost, at the right.
Private Function IsTurned(ByVal Item As Control) As Boolean
    If mForm <> 0 Then IsTurned = FormObject(Item.FormAddress).OwnRight
End Function

Private Sub PutItem(ByVal Item As Menu, ByVal Place As Long, ByVal IsNew As Boolean)
    Dim d(0 To 9) As LongLong, p As LongLong, s As String, i As Long      ' MENUITEMINFOW
    p = VarPtr(d(0))
    MemLong(p) = 80
    MemLong(p + 4) = &H147                                                ' MIIM_STATE, ID, SUBMENU, STRING, FTYPE
    If Item.IsBar Then MemLong(p + 8) = &H800                             ' MFT_SEPARATOR
    If FormObject(Item.FormAddress).OwnRight Then
        MemLong(p + 8) = MemLong(p + 8) Or &H2000                         ' MFT_RIGHTORDER
        If mForm <> 0 Then MemLong(p + 8) = MemLong(p + 8) Or &H4000      ' MFT_RIGHTJUSTIFY
    End If
    MemLong(p + 12) = IIf(Item.IsOn And Not Item.IsBar, 0, 3) Or IIf(Item.IsChecked, 8, 0)      ' MFS_GRAYED, MFS_CHECKED
    MemLong(p + 16) = Item.Id
    If Not Item.Row Is Nothing Then d(3) = Item.Row.Handle
    s = Item.ShownText() & ""
    d(7) = StrPtr(s)
    If Not IsNew Then Win32.SetMenuItemInfoW mHandle, Place, 1, p: Exit Sub
    Win32.InsertMenuItemW mHandle, Place, 1, p
    If mShownCount > UBound(mShown) Then ReDim Preserve mShown(0 To mShownCount * 2)
    For i = mShownCount To Place + 1 Step -1: mShown(i) = mShown(i - 1): Next
    mShown(Place) = ObjPtr(Item)
    mShownCount = mShownCount + 1
End Sub

' The form's window goes.
Public Sub Finish()
    Empty1
    Win32.DestroyMenu mHandle
    mHandle = 0
End Sub
