VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MenuBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The menus of a form: the bar, the number that Windows knows each item by, the shortcuts. Menu.cls makes it when a form has one.
Option Explicit

Private mForm As LongLong         ' the form's address; 0 when its window is gone
Private mTop As MenuRow           ' the titles
Private mItems() As LongLong      ' the address of each Menu; its number is the place here and 1; 0 for one that is gone
Private mCount As Long

Public Sub Start(ByVal Form As LongLong)
    mForm = Form
    ReDim mItems(0 To 15)
    Set mTop = New MenuRow
    mTop.Start Form
End Sub

Public Property Get Top() As MenuRow
    Set Top = mTop
End Property

' A number for Item.
Public Function Join(ByVal Item As Menu) As Long
    Dim i As Long
    Do While i < mCount
        If mItems(i) = 0 Then Exit Do
        i = i + 1
    Loop
    If i > UBound(mItems) Then ReDim Preserve mItems(0 To i * 2)
    mItems(i) = ObjPtr(Item)
    If i = mCount Then mCount = mCount + 1
    Join = i + 1
End Function

Public Sub Leave(ByVal Id As Long)
    mItems(Id - 1) = 0
End Sub

' All that the .frm says is known: Windows gets it.
Public Sub Fill()
    Dim i As Long, m As Menu
    For i = 0 To mCount - 1
        If mItems(i) <> 0 Then
            Set m = ControlAt(mItems(i))
            If Not m.Row Is Nothing Then m.Row.Fill
        End If
    Next
    mTop.Fill
End Sub

' A title is visible: the form has a bar.
Public Property Get IsSeen() As Boolean
    IsSeen = mTop.Seen > 0
End Property

' The window has the bar or not. (Windows sends WM_SIZE when that changes.)
Public Sub ShowBar()
    If mForm <> 0 Then FormObject(mForm).PutBar IIf(IsSeen, mTop.Handle, 0)
End Sub

' The menu that lists the windows of an MDI form (WindowList), 0 when there is none.
Public Property Get ListHandle() As LongLong
    Dim i As Long, m As Menu
    For i = 0 To mCount - 1
        If mItems(i) <> 0 Then
            Set m = ControlAt(mItems(i))
            If m.ListsWindows Then ListHandle = m.RowNow().Handle: Exit Property
        End If
    Next
End Property

' The menu Handle opens: Click of what it belongs to, which may still change its items.
Friend Function Has(ByVal Handle As LongLong) As Boolean
    Dim i As Long, m As Menu
    For i = 0 To mCount - 1
        If mItems(i) <> 0 Then
            Set m = ControlAt(mItems(i))
            If Not m.Row Is Nothing Then If m.Row.Handle = Handle Then Has = True: Exit Function
        End If
    Next
End Function

Public Sub Opening(ByVal Handle As LongLong)
    Dim i As Long, m As Menu
    For i = 0 To mCount - 1
        If mItems(i) <> 0 Then
            Set m = ControlAt(mItems(i))
            If Not m.Row Is Nothing Then
                If m.Row.Handle = Handle Then
                    If m.IsOn Then m.RaiseClick
                    Exit Sub
                End If
            End If
        End If
    Next
End Sub

' WM_MENUSELECT: Highlight of the item that is lit now. W: its number, or its place when it is a menu, and its state; L: the menu that it is in.
Public Sub Lit(ByVal W As LongLong, ByVal L As LongLong)
    Dim state As Long, i As Long, m As Menu, under As LongLong
    state = (W \ 65536) And 65535
    If (state And &H2800) <> 0 Then Exit Sub       ' MF_SEPARATOR, MF_SYSMENU (all: the menus are left)
    i = W And 65535
    If (state And 16) = 0 Then                     ' MF_POPUP
        If i < 1 Or i > mCount Then Exit Sub
        If mItems(i - 1) = 0 Then Exit Sub
        Set m = ControlAt(mItems(i - 1))
        m.RaiseHighlight
        Exit Sub
    End If
    under = Win32.GetSubMenu(L, i)
    If under = 0 Then Exit Sub
    For i = 0 To mCount - 1
        If mItems(i) <> 0 Then
            Set m = ControlAt(mItems(i))
            If Not m.Row Is Nothing Then If m.Row.Handle = under Then m.RaiseHighlight: Exit Sub
        End If
    Next
End Sub

' The item with the number Id, or Nothing.
Public Function ItemNumbered(ByVal Id As LongLong) As Menu
    If Id >= 1 And Id <= mCount Then Set ItemNumbered = ControlAt(mItems(Id - 1))
End Function

' The user chose the item with the number Id.
Public Sub Chosen(ByVal Id As Long)
    Dim c As Control
    If Id < 1 Or Id > mCount Then Exit Sub
    Set c = ControlAt(mItems(Id - 1))
    If c Is Nothing Then Exit Sub
    If c.IsOn Then c.RaiseClick
End Sub

' The keys of a shortcut were pressed (MenuAccelConstants): False when no item takes them. The menus above the item get their Click
' first, as if the user opened them: a program sets there what is enabled now.
Public Function Shortcut(ByVal Keys As Long) As Boolean
    Dim i As Long, m As Menu, way() As LongLong, n As Long, c As Control, at As LongLong
    For i = 0 To mCount - 1
        If mItems(i) <> 0 Then
            Set m = ControlAt(mItems(i))
            If m.KeysNow = Keys Then Exit For
        End If
        Set m = Nothing
    Next
    If m Is Nothing Then Exit Function
    ReDim way(0 To 15)
    at = ObjPtr(m)
    Do While at <> mForm
        If n > UBound(way) Then ReDim Preserve way(0 To n * 2)
        way(n) = at
        n = n + 1
        at = ControlAt(at).BoxAddress
    Loop
    For i = n - 1 To 0 Step -1
        Set c = ControlAt(way(i))
        If c.IsGone Or Not c.OwnShown Or Not c.IsOn Then Exit Function
        If i = 0 Then Shortcut = True
        c.RaiseClick
        If mForm = 0 Then Shortcut = True: Exit Function                  ' (its Click unloaded the form)
    Next
End Function

' The form's window goes.
Public Sub Finish()
    Dim i As Long, m As Menu
    mForm = 0
    For i = 0 To mCount - 1
        If mItems(i) <> 0 Then
            Set m = ControlAt(mItems(i))
            If Not m.Row Is Nothing Then m.Row.Finish
        End If
    Next
    mTop.Finish
End Sub
