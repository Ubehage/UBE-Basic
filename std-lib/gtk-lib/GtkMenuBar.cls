VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkMenuBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' All menus of a GtkForm. GTK shows them from models (GtkMenuRow); each menu that opens tells, so that its Click comes before its items are seen and may still
' change them.
Option Explicit

Public Pending As Boolean         ' an item was chosen, and its Click is to come

Private mForm As LongLong
Private mTop As GtkMenuRow
Private mItems() As LongLong      ' the GtkMenus by their numbers, from 1 on
Private mCount As Long
Private mBar As LongLong          ' GTK's menu bar, 0 until there is one
Private mActions As LongLong
Private mTimer As Long            ' changes are to be shown
Private mBlock As LongLong
Private mOpen As Long             ' how many menus are open
Private mInput As LongLong        ' GtkInputs when the last open one was closed
Private mBack As Boolean          ' GTK gave the keys to the bar after that
Private mPopup As LongLong        ' the one of PopupMenu, 0 when there is none
Private mClosed() As LongLong     ' on Windows: those that were closed since the first one opened
Private mLast As Long             ' how many these are
Private mShut As LongLong         ' the one in another one that a press closed, and GtkReleases then
Private mShutAt As LongLong
Private mDeep As Boolean          ' one of them was in another one

Public Sub Start(ByVal Form As LongLong)
    mForm = Form
    ReDim mItems(0 To 15)
    Set mTop = New GtkMenuRow
    mTop.Start
End Sub

Public Property Get Top() As GtkMenuRow
    Set Top = mTop
End Property

Friend Function Join(ByVal Item As GtkMenu) As Long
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

' All that the .frm says is known: the bar is made.
Public Sub Fill()
    Dim f As GtkForm
    Set f = GtkFormAt(mForm)
    mActions = g_simple_action_group_new()
    gtk_widget_insert_action_group f.Widget, U("ube"), mActions
    FillStale
    mBar = gtk_popover_menu_bar_new_from_model(mTop.Model)
    gtk_box_prepend f.BoxWidget, mBar
    ShowBar
End Sub

Private Sub ShowBar()
    HookBar
    gtk_widget_set_visible mBar, IIf(mTop.Seen(0, False) Is Nothing, 0, 1)
    GtkFormAt(mForm).BarChanged
End Sub

' What it takes from the window, in units.
Public Property Get Height() As Long
    Dim n(0 To 1) As Long
    If mBar = 0 Then Exit Property
    If gtk_widget_get_visible(mBar) = 0 Then Exit Property
    gtk_widget_measure mBar, 1, -1, VarPtr(n(0)), VarPtr(n(1)), 0, 0
    Height = n(1)
End Property

Public Property Get IsOpen() As Boolean
    IsOpen = mOpen > 0
End Property

' Something changed: it is shown in a moment, with all else that changes until then.
Public Sub Ask()
    If mBar <> 0 And mTimer = 0 Then mTimer = TimeStart(mForm, 0, mBlock, sgMenusStale)
End Sub

Public Sub Flush()
    mTimer = 0
    SysFree mBlock
    If mOpen = 0 Then LetGo
    If mBack And mOpen = 0 And mForm <> 0 Then GtkFormAt(mForm).KeysBack
    mBack = False
    If mForm <> 0 Then Renew
End Sub

Private Sub Renew()
    Dim was As Boolean
    was = mTop.IsStale
    FillStale
    If was Then ShowBar
End Sub

Private Sub FillStale()
    Dim i As Long, m As GtkMenu
    For i = 0 To mCount - 1
        If mItems(i) <> 0 Then
            Set m = GtkControlAt(mItems(i))
            If Not m.Row Is Nothing Then If m.Row.IsStale Then m.Row.Fill mActions, False
        End If
    Next
    If mTop.IsStale Then mTop.Fill mActions, True
End Sub

' ---------------------------------------------------------------- menus that open

Private Function IsPopover(ByVal W As LongLong) As Boolean
    IsPopover = g_type_check_instance_is_a(W, gtk_popover_menu_get_type()) <> 0
End Function

' GTK has a widget for each visible title, in their order, with its menu in it.
Private Sub HookBar()
    Dim w As LongLong, p As LongLong, i As Long, m As GtkMenu
    w = gtk_widget_get_first_child(mBar)
    Do While w <> 0
        Set m = mTop.Seen(i, False)
        If m Is Nothing Then Exit Sub
        gtk_widget_set_sensitive w, -CLng(m.IsOn)
        p = gtk_widget_get_last_child(w)
        If p <> 0 Then If IsPopover(p) Then Hook p, m
        i = i + 1
        w = gtk_widget_get_next_sibling(w)
    Loop
End Sub

Private Sub Hook(ByVal Popover As LongLong, ByVal M As GtkMenu)
    Dim is1 As Boolean
    is1 = g_object_get_data(Popover, U("ube-menu")) <> 0
    g_object_set_data Popover, U("ube-menu"), ObjPtr(M)
    If is1 Then Exit Sub
    Listen Popover, "show", mForm, sgMenuOpens
    Listen Popover, "hide", mForm, sgMenuCloses
End Sub

' The menus under an open one: in the order of those of its items that have items.
Private Sub HookUnder(ByVal W As LongLong, ByVal Row As GtkMenuRow, ByRef N As Long)
    Dim m As GtkMenu
    W = gtk_widget_get_first_child(W)
    Do While W <> 0
        If IsPopover(W) Then
            Set m = Row.Seen(N, True)
            If m Is Nothing Then Exit Sub
            N = N + 1
            Hook W, m
            gtk_widget_set_sensitive gtk_widget_get_parent(W), -CLng(m.IsOn)
        Else
            HookUnder W, Row, N
        End If
        W = gtk_widget_get_next_sibling(W)
    Loop
End Sub

Public Sub Opening(ByVal Popover As LongLong)
    Dim m As GtkMenu, n As Long
    mOpen = mOpen + 1
    g_object_set_data Popover, U("ube-kept"), GtkPressesCame - GtkPressesTold
    Set m = GtkControlAt(g_object_get_data(Popover, U("ube-menu")))
    If m Is Nothing Then Exit Sub
    If m.Row.Count = 0 Then gtk_popover_popdown Popover: m.Chosen: Exit Sub           ' (a title without items)
    ' (GTK opens one by itself a moment after the mouse came to it; the program may wait for another thread by then)
    ' (a click on the item of a menu that is open closes it at the press, and opens it at the release or with a move before that: it stays open, so it has no second Click)
    n = GtkReleases - mShutAt
    If Popover = mShut And (n = 0 Or (n = 1 And GtkEventNow = 3)) Then                                         ' GDK_BUTTON_RELEASE
    ElseIf m.IsOn Then
        If GtkHolds Then m.Chosen Else m.RaiseClick
    End If
    mShut = 0: n = 0
    If mForm = 0 Then Exit Sub
    FillStale
    If Not m.Row Is Nothing Then HookUnder Popover, m.Row, n
End Sub

Public Sub Closing(ByVal Popover As LongLong)
    If mOpen > 0 Then mOpen = mOpen - 1
    mShut = 0
    ' (GDK has kept a press to itself since it opened)
    If mOpen > 0 Then If GtkPressesCame - GtkPressesTold > g_object_get_data(Popover, U("ube-kept")) Then mShut = Popover: mShutAt = GtkReleases
#If Win32 Then
    If mOpen > 0 Then mDeep = True
    If mLast = 0 Then ReDim mClosed(0 To 7)
    If mLast > UBound(mClosed) Then ReDim Preserve mClosed(0 To mLast * 2)
    mClosed(mLast) = g_object_ref(Popover)
    mLast = mLast + 1
#End If
    If Popover = mPopup Then mPopup = 0
    ' (GTK had the keys go to the menu: the control that has the focus gets them again)
    If mOpen = 0 Then mInput = GtkInputs: GtkFormAt(mForm).KeysBack: Ask
End Sub

' Another widget of the window has the keys. On Windows GTK gives them to the title a moment after its menu was closed: then the control gets them again. (With a
' key or a press since then it is the user who goes to the bar.)
Public Sub KeysMoved(ByVal Widget As LongLong)
    If mBar = 0 Or Widget = 0 Or mOpen > 0 Or mInput <> GtkInputs Or mInput = 0 Then Exit Sub
    If gtk_widget_is_ancestor(Widget, mBar) <> 0 Then mBack = True: Ask
End Sub

' On Windows GDK leaves the keyboard with a menu that was closed in another one, and the form gets no key any more: it lets go when the menu's surface goes.
' (GTK makes a new one when the menu opens again.)
Private Sub LetGo()
    Dim i As Long
    For i = 0 To mLast - 1
        If mDeep Then If gtk_widget_get_visible(mClosed(i)) = 0 Then gtk_widget_unrealize mClosed(i)
        g_object_unref mClosed(i)
    Next
    mLast = 0: mDeep = False
End Sub

' The items of M at a place of the form's area; returns when a choice is made and its Click is over.
Friend Sub OpenPopup(ByVal M As GtkMenu, ByVal Flags As Long, ByVal X As Long, ByVal Y As Long, ByVal Bold As GtkMenu)
    Dim p As LongLong, r(0 To 3) As Long, f As GtkForm
    If M.Row Is Nothing Then FormError 428
    If mPopup <> 0 Then Exit Sub
    Set f = GtkFormAt(mForm)
    Set M.Row.DefaultItem = Bold
    FillStale
    p = gtk_popover_menu_new_from_model_full(M.Row.Model, 1)                             ' GTK_POPOVER_MENU_NESTED
    gtk_popover_set_has_arrow p, 0
    gtk_widget_set_halign p, IIf((Flags And 8) <> 0, 2, IIf((Flags And 4) <> 0, 3, 1))
    gtk_widget_set_parent p, f.Area
    r(0) = X: r(1) = Y: r(2) = 1: r(3) = 1
    gtk_popover_set_pointing_to p, VarPtr(r(0))
    Hook p, M
    mPopup = p
    gtk_popover_popup p
    GtkSys.Ask
    Do While mPopup <> 0 And mForm <> 0
        GtkSys.GuestWait
    Loop
    If mForm = 0 Then Exit Sub
    GtkSys.GuestTurn
    Do While Pending And mForm <> 0
        GtkSys.GuestWait
    Loop
    If mForm = 0 Then Exit Sub
    gtk_widget_unparent p
    ' (in the menu bar the same menu has none)
    If Not M.Row Is Nothing And Not Bold Is Nothing Then Set M.Row.DefaultItem = Nothing: Ask
End Sub

' ---------------------------------------------------------------- shortcuts

' The keys as MenuAccelConstants count them; 0: they are none of those.
Private Function KeysOf(ByVal Key As Long, ByVal Shift As Long) As Long
    Select Case Key
    Case 65 To 90: If Shift = 2 Then KeysOf = Key - 64
    Case 112 To 123
        If Key = 121 Or Shift > 3 Then Exit Function
        KeysOf = Key - 111
        If KeysOf > 10 Then KeysOf = KeysOf - 1
        KeysOf = 26 + KeysOf + Choose(Shift + 1, 0, 22, 11, 33)
    Case 45: If Shift = 2 Then KeysOf = 71 Else If Shift = 1 Then KeysOf = 72
    Case 46: If Shift < 2 Then KeysOf = 73 + Shift
    Case 8: If Shift = 4 Then KeysOf = 75
    End Select
End Function

' False when no item takes them. The menus above the item get their Click first, as if the user opened them: a program sets there what is enabled now.
Public Function Shortcut(ByVal Key As Long, ByVal Shift As Long) As Boolean
    Dim i As Long, m As GtkMenu, way() As LongLong, n As Long, c As GtkControl, at As LongLong, keys As Long
    keys = KeysOf(Key, Shift)
    If keys = 0 Then Exit Function
    For i = 0 To mCount - 1
        If mItems(i) <> 0 Then
            Set m = GtkControlAt(mItems(i))
            If m.KeysNow = keys Then Exit For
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
        at = GtkControlAt(at).BoxAddress
    Loop
    For i = n - 1 To 0 Step -1
        Set c = GtkControlAt(way(i))
        If c.IsGone Or Not c.OwnShown Or Not c.IsOn Then Exit Function
        If i = 0 Then Shortcut = True
        c.RaiseClick
        If mForm = 0 Then Shortcut = True: Exit Function                  ' (its Click unloaded the form)
    Next
End Function

' The form's window goes.
' The rows of all menus: they go after the window.
Friend Sub KeepRows(ByRef Rows() As GtkMenuRow)
    Dim i As Long, m As GtkMenu
    ReDim Rows(0 To mCount)
    For i = 0 To mCount - 1
        If mItems(i) <> 0 Then Set m = GtkControlAt(mItems(i)): Set Rows(i) = m.Row
    Next
    Set Rows(mCount) = mTop
End Sub

Public Sub Finish()
    If mTimer <> 0 Then TimeEnds mTimer, mBlock: mTimer = 0
    mDeep = False
    LetGo
    If mActions <> 0 Then g_object_unref mActions
    mActions = 0: mBar = 0: mForm = 0: mPopup = 0
End Sub
