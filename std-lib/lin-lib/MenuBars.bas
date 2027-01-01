Attribute VB_Name = "MenuBars"
' Windows' menus: the menus themselves, a window's menu bar, popup menus and what the mouse and the keys do in them. The procedures with
' Windows' names do what Windows' do. A menu's handle is the address of its MenuData.
Option Explicit

Private Const POPUP_CLASS As String = "UBE.Popup"
Private Const BAR_OF As String = "UBE.Menu"          ' the property of a window that holds its menu's handle
Private Const NOWHERE As Long = &H80000000
Public Const BY_KEY As Long = &H100000               ' for TrackPopupMenu: a window's own menu, opened with a key

Public MenuLetters As Boolean             ' popup menus show the letters of their items also when the mouse opened them
Public PerThread MenuEndKey As Long       ' the key that ended a menu opened with BY_KEY: Esc, Left or Right, 0 for none of them
Private PerThread mFirst As MenuData                ' all menus: the list holds the one reference that a handle stands for

' The menu that is open now. (There is never more than one: Windows refuses a second one too.)
Private PerThread mOwner As LongLong                ' the window that is told what happens, 0 when no menu is open
Private PerThread mFlags As Long                    ' TPM_ ...
Private PerThread mTop As MenuPane                  ' the bar, or the first popup
Private PerThread mLast As MenuPane                 ' the innermost one that is open
Private PerThread mLook As Long                     ' how the menu looks that is being drawn (Styles)
Private PerThread mDone As Boolean
Private PerThread mAnswer As Long                   ' the number of the item that was chosen
Private PerThread mByMouse As Boolean               ' the last choice was the mouse's
Private PerThread mKeys As Boolean                  ' the keys were used: the letters of the bar are underlined
Private PerThread mPressed As Boolean               ' a button is down since a menu is open
Private PerThread mHeld As Boolean                  ' it was down already when a popup menu came
Private PerThread mX As Long                         ' where the mouse was last
Private PerThread mY As Long
Private PerThread mKnown As Boolean                  ' the class of the popup windows is
Private PerThread mToggle As Boolean                ' the button went down on the title whose menu is open
Private PerThread mOpens As Boolean                 ' the menus of the bar open as soon as their title is chosen
Private PerThread mCancelled As Boolean             ' something else ended it: the mouse is let go first
Private PerThread mAltKey As Long                   ' 18 or 121: Alt or F10 went down, and nothing since

' ---------------------------------------------------------------- menus

Public Function CreateMenu() As LongPtr
    CreateMenu = NewMenu()
End Function

Public Function CreatePopupMenu() As LongPtr
    CreatePopupMenu = NewMenu()
End Function

Private Function NewMenu() As LongLong
    Dim m As MenuData
    Set m = New MenuData
    Set m.NextOne = mFirst
    Set mFirst = m
    NewMenu = ObjPtr(m)
End Function

' The menu of a handle, Nothing for what is none.
Public Function MenuAt(ByVal hMenu As LongPtr) As MenuData
    Dim m As MenuData
    Set m = mFirst
    Do Until m Is Nothing
        If ObjPtr(m) = hMenu Then Exit Do
        Set m = m.NextOne
    Loop
    Set MenuAt = m
End Function

' The menus under it go too.
Public Function DestroyMenu(ByVal hMenu As LongPtr) As Long
    Dim m As MenuData, before As MenuData, i As Long, r As Long
    Set m = MenuAt(hMenu)
    If m Is Nothing Then Exit Function
    If m Is mFirst Then
        Set mFirst = m.NextOne
    Else
        Set before = mFirst
        Do Until before.NextOne Is m
            Set before = before.NextOne
        Loop
        Set before.NextOne = m.NextOne
    End If
    Set m.NextOne = Nothing
    For i = 0 To m.Count - 1
        If m.Item(i).Under <> 0 Then r = DestroyMenu(m.Item(i).Under)
    Next
    DestroyMenu = 1
End Function

Public Function GetMenuItemCount(ByVal hMenu As LongPtr) As Long
    Dim m As MenuData
    Set m = MenuAt(hMenu)
    If m Is Nothing Then GetMenuItemCount = -1 Else GetMenuItemCount = m.Count
End Function

Public Function GetSubMenu(ByVal hMenu As LongPtr, ByVal nPos As Long) As LongPtr
    Dim it As MenuItem
    If FindItem(hMenu, nPos, True, it) >= 0 Then GetSubMenu = it.Under
End Function

' The place of an item in its menu, -1 for none; Menu becomes that menu: by number, it may be in one under it, and one that has a menu
' itself is meant only when there is no other.
Private Function FindItem(ByRef Menu As LongPtr, ByVal Item As Long, ByVal ByPlace As Boolean, ByRef Found As MenuItem) As Long
    Dim m As MenuData, i As Long, h As LongPtr, second As Long
    FindItem = -1: second = -1
    Set m = MenuAt(Menu)
    If m Is Nothing Then Exit Function
    If ByPlace Then
        Set Found = m.Item(Item)
        If Not Found Is Nothing Then FindItem = Item
        Exit Function
    End If
    For i = 0 To m.Count - 1
        Set Found = m.Item(i)
        If Found.Under <> 0 Then
            h = Found.Under
            FindItem = FindItem(h, Item, False, Found)
            If FindItem >= 0 Then Menu = h: Exit Function
            If second < 0 And m.Item(i).Id = Item Then second = i
        ElseIf Found.Id = Item Then
            FindItem = i
            Exit Function
        End If
    Next
    Set Found = m.Item(second)
    FindItem = second
End Function

Public Function InsertMenuItemW(ByVal hMenu As LongPtr, ByVal item As Long, ByVal fByPosition As Long, ByVal lpmi As LongPtr) As Long
    Dim m As MenuData, it As MenuItem, at As Long
    Set m = MenuAt(hMenu)
    If m Is Nothing Or lpmi = 0 Then Exit Function
    at = item
    If fByPosition = 0 Then
        at = FindItem(hMenu, item, False, it)
        Set m = MenuAt(hMenu)
    End If
    Set it = New MenuItem
    If Not TakeInfo(it, lpmi) Then Exit Function
    m.Insert at, it
    Touched m, m.PlaceOf(it), 1
    InsertMenuItemW = 1
End Function

Public Function SetMenuItemInfoW(ByVal hMenu As LongPtr, ByVal item As Long, ByVal fByPosition As Long, ByVal lpmi As LongPtr) As Long
    Dim it As MenuItem
    If FindItem(hMenu, item, fByPosition <> 0, it) < 0 Then Exit Function
    If TakeInfo(it, lpmi) Then SetMenuItemInfoW = 1: Touched MenuAt(hMenu), 0, 0
End Function

' What a MENUITEMINFOW says of an item. False: there is no such menu for it.
Private Function TakeInfo(ByVal It As MenuItem, ByVal P As LongLong) As Boolean
    Dim mask As Long, texts As Boolean, s As String, n As Long
    mask = MemLong(P + 4)
    If (mask And 4) <> 0 And MemLongLong(P + 24) <> 0 Then If MenuAt(MemLongLong(P + 24)) Is Nothing Then Exit Function
    If (mask And &H110) <> 0 Then It.Kind = MemLong(P + 8)            ' MIIM_FTYPE, MIIM_TYPE
    If (mask And 1) <> 0 Then It.State = (It.State And &H1000) Or MemLong(P + 12)       ' (MFS_DEFAULT stays)
    If (mask And 2) <> 0 Then It.Id = MemLong(P + 16)
    If (mask And 4) <> 0 Then
        If It.Under <> 0 And It.Under <> MemLongLong(P + 24) Then n = DestroyMenu(It.Under): n = 0
        It.Under = MemLongLong(P + 24)
    End If
    If (mask And 32) <> 0 Then It.Data = MemLongLong(P + 48)
    If (mask And 128) <> 0 Then It.Picture = MemLongLong(P + 72)
    texts = (mask And 64) <> 0 Or ((mask And 16) <> 0 And (It.Kind And &H904) = 0)
    If texts Then
        P = MemLongLong(P + 56)
        If P <> 0 Then
            Do While MemInteger(P + n * 2) <> 0: n = n + 1: Loop
            s = Space$(n)
            MemCopy StrPtr(s), P, n * 2
        End If
        It.Text = s: It.HasText = True
    End If
    If Not It.HasText And It.Picture = 0 Then It.Kind = &H800: mask = mask Or 1      ' (nothing to show: a line)
    If It.IsLine And (mask And &H111) <> 0 Then It.State = It.State Or 3
    TakeInfo = True
End Function

Public Function GetMenuItemInfoW(ByVal hMenu As LongPtr, ByVal item As Long, ByVal fByPosition As Long, ByVal lpmi As LongPtr) As Long
    Dim it As MenuItem, mask As Long, room As Long, p As LongLong, s As String
    If FindItem(hMenu, item, fByPosition <> 0, it) < 0 Then Exit Function
    mask = MemLong(lpmi + 4)
    If (mask And &H110) <> 0 Then MemLong(lpmi + 8) = it.Kind
    If (mask And 1) <> 0 Then MemLong(lpmi + 12) = it.State
    If (mask And 2) <> 0 Then MemLong(lpmi + 16) = it.Id
    If (mask And 4) <> 0 Then MemLongLong(lpmi + 24) = it.Under
    If (mask And 8) <> 0 Then MemLongLong(lpmi + 32) = 0: MemLongLong(lpmi + 40) = 0
    If (mask And 32) <> 0 Then MemLongLong(lpmi + 48) = it.Data
    If (mask And 128) <> 0 Then MemLongLong(lpmi + 72) = it.Picture
    If (mask And 80) <> 0 Then
        p = MemLongLong(lpmi + 56): room = MemLong(lpmi + 64)
        s = it.Text
        If (mask And 16) <> 0 And (s = "" Or it.IsLine) Then
            MemLongLong(lpmi + 56) = 0
            If it.IsLine Then room = 0
        End If
        If p <> 0 And room > 0 Then
            If Len(s) > room - 1 Then s = Left$(s, room - 1)
            If Len(s) > 0 Then MemCopy p, StrPtr(s), Len(s) * 2
            MemInteger(p + Len(s) * 2) = 0
        End If
        MemLong(lpmi + 64) = Len(s)
    End If
    GetMenuItemInfoW = 1
End Function

' (The menu under it stays.)
Public Function RemoveMenu(ByVal hMenu As LongPtr, ByVal uPosition As Long, ByVal uFlags As Long) As Long
    Dim it As MenuItem, at As Long
    at = FindItem(hMenu, uPosition, (uFlags And 1024) <> 0, it)       ' MF_BYPOSITION
    If at < 0 Then Exit Function
    MenuAt(hMenu).Remove at
    Touched MenuAt(hMenu), at, -1
    RemoveMenu = 1
End Function

' Its state and kind in one number; the number of items above that for one with a menu.
Public Function GetMenuState(ByVal hMenu As LongPtr, ByVal uId As Long, ByVal uFlags As Long) As Long
    Dim it As MenuItem, n As Long
    GetMenuState = -1
    If FindItem(hMenu, uId, (uFlags And 1024) <> 0, it) < 0 Then Exit Function
    n = it.State Or it.Kind
    If it.Under <> 0 Then n = (n And 255) Or 16: If GetMenuItemCount(it.Under) > 0 Then n = n + GetMenuItemCount(it.Under) * 256
    GetMenuState = n
End Function

Public Function EnableMenuItem(ByVal hMenu As LongPtr, ByVal uIDEnableItem As Long, ByVal uEnable As Long) As Long
    EnableMenuItem = PutState(hMenu, uIDEnableItem, uEnable, 3)
End Function

Public Function CheckMenuItem(ByVal hMenu As LongPtr, ByVal uIDCheckItem As Long, ByVal uCheck As Long) As Long
    CheckMenuItem = PutState(hMenu, uIDCheckItem, uCheck, 8)
End Function

' The bits Which of an item's state become those of Flags; returns what they were, -1 for no item.
Private Function PutState(ByVal Menu As LongPtr, ByVal Item As Long, ByVal Flags As Long, ByVal Which As Long) As Long
    Dim it As MenuItem
    PutState = -1
    If FindItem(Menu, Item, (Flags And 1024) <> 0, it) < 0 Then Exit Function
    PutState = it.State And Which
    it.State = (it.State And Not Which) Or (Flags And Which)
    Touched MenuAt(Menu), 0, 0
End Function

' The one item with bold letters, -1 for none. (Not one of a menu under it, though a number may mean that.)
Public Function SetMenuDefaultItem(ByVal hMenu As LongPtr, ByVal uItem As Long, ByVal fByPos As Long) As Long
    Dim m As MenuData, i As Long, at As Long, h As LongPtr, it As MenuItem
    Set m = MenuAt(hMenu)
    If m Is Nothing Then Exit Function
    h = hMenu: at = -1
    If uItem <> -1 Then
        at = FindItem(h, uItem, fByPos <> 0, it)
        If at < 0 Or h <> hMenu Then Exit Function
        If it.IsLine Then Exit Function
    End If
    For i = 0 To m.Count - 1
        m.Item(i).State = (m.Item(i).State And Not &H1000) Or IIf(i = at, &H1000, 0)
    Next
    Touched m, 0, 0
    SetMenuDefaultItem = 1
End Function

' ---------------------------------------------------------------- the menu of a window

Public Function GetMenu(ByVal hWnd As LongPtr) As LongPtr
    GetMenu = Win32.GetPropW(hWnd, StrPtr(BAR_OF))
End Function

Public Function SetMenu(ByVal hWnd As LongPtr, ByVal hMenu As LongPtr) As Long
    If hMenu <> 0 Then If MenuAt(hMenu) Is Nothing Then Exit Function
    SwapMenu hWnd, hMenu
    SetMenu = DrawMenuBar(hWnd)
End Function

' The same, but the window stays as it is until DrawMenuBar.
Public Sub SwapMenu(ByVal hWnd As LongPtr, ByVal hMenu As LongPtr)
    Dim r As LongLong
    If hMenu = 0 Then r = Win32.RemovePropW(hWnd, StrPtr(BAR_OF)) Else Win32.SetPropW hWnd, StrPtr(BAR_OF), hMenu
End Sub

' (The window asks for its client area again, and so for the bar's height.)
Public Function DrawMenuBar(ByVal hWnd As LongPtr) As Long
    DrawMenuBar = Win32.SetWindowPos(hWnd, 0, 0, 0, 0, 0, 55)         ' SWP_FRAMECHANGED, NOACTIVATE, NOZORDER, NOMOVE, NOSIZE
End Function

' How high the bar is in a window Wide pixels wide, 0 without one.
Public Function MenuBarHigh(ByVal hWnd As LongPtr, ByVal Wide As Long) As Long
    Dim m As MenuData
    Set m = MenuAt(GetMenu(hWnd))
    If m Is Nothing Then Exit Function
    If m.Count = 0 Then Exit Function
    m.LayBar Wide
    MenuBarHigh = m.High
End Function

Public Sub MenuBarPaint(ByVal hWnd As LongPtr, ByVal Dc As LongPtr)
    BarPaint hWnd, Dc, Win32.GetActiveWindow() <> hWnd
End Sub

Public Sub BarPaint(ByVal hWnd As LongPtr, ByVal Dc As LongPtr, ByVal Faded As Boolean)
    Dim m As MenuData, r(0 To 3) As Long
    Set m = MenuAt(GetMenu(hWnd))
    If m Is Nothing Then Exit Sub
    BarPlace hWnd, r
    If ProjectStyled <> 0 Then mLook = WindowLook(hWnd)
    m.PaintBar Dc, r(2) - r(0), r(3) - r(1), Faded, mKeys And hWnd = mOwner
    mLook = LOOK_CLASSIC
End Sub

' Where the bar is on the screen: over the client area.
Private Sub BarPlace(ByVal hWnd As LongLong, R() As Long)
    Dim c(0 To 3) As Long, edge As Long
    Win32.GetClientRect hWnd, VarPtr(c(0))
    R(0) = 0: R(1) = 0
    Win32.ClientToScreen hWnd, VarPtr(R(0))
    If (Win32.GetWindowLongPtrW(hWnd, -20) And 512) <> 0 Then edge = Win32.GetSystemMetrics(45)      ' WS_EX_CLIENTEDGE, SM_CXEDGE
    R(0) = R(0) - edge
    R(2) = R(0) + c(2) + 2 * edge: R(3) = R(1) - edge
    R(1) = R(3) - MenuBarHigh(hWnd, R(2) - R(0))
End Sub

Private Sub RedrawBar(ByVal hWnd As LongLong)
    Dim dc As LongLong, r(0 To 3) As Long, w(0 To 3) As Long
    If Win32.IsWindowVisible(hWnd) = 0 Then Exit Sub
    BarPlace hWnd, r
    Win32.GetWindowRect hWnd, VarPtr(w(0))
    dc = Win32.GetWindowDC(hWnd)
    Win32.SetViewportOrgEx dc, r(0) - w(0), r(1) - w(1), 0
    MenuBarPaint hWnd, dc
    Win32.ReleaseDC hWnd, dc
End Sub

' ---------------------------------------------------------------- what is on the screen

' The class of the popup windows, made known at the first one.
Private Function PopupClass() As LongLong
    Dim wc(0 To 9) As LongLong            ' WNDCLASSEXW
    If Not mKnown Then
        mKnown = True
        MemLong(VarPtr(wc(0))) = 80
        MemLong(VarPtr(wc(0)) + 4) = &H20800                          ' CS_DROPSHADOW, CS_SAVEBITS
        wc(1) = AddressOf PopupProc
        wc(3) = SysInstance()
        wc(5) = Win32.LoadCursorW(0, 32512)
        wc(8) = StrPtr(POPUP_CLASS)
        Win32.RegisterClassExW VarPtr(wc(0))
    End If
    PopupClass = StrPtr(POPUP_CLASS)
End Function

Private Function PopupProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim p As MenuPane, ps(0 To 9) As LongLong, dc As LongLong
    Set p = mLast
    Do Until p Is Nothing
        If p.Window = hWnd Then Exit Do
        Set p = p.Above
    Loop
    If Not p Is Nothing Then
        Select Case Msg
        Case 15                                                       ' WM_PAINT
            Settle
            dc = Win32.BeginPaint(hWnd, VarPtr(ps(0)))
            PaintPopup p, dc
            Win32.EndPaint hWnd, VarPtr(ps(0))
            Exit Function
        Case 791, 792: PaintPopup p, W: Exit Function                 ' WM_PRINT, WM_PRINTCLIENT
        Case 20: PopupProc = 1: Exit Function                         ' WM_ERASEBKGND
        Case 33: PopupProc = 3: Exit Function                         ' WM_MOUSEACTIVATE: MA_NOACTIVATE
        Case 275: TimeCame p, W: Exit Function                        ' WM_TIMER
        Case 481: PopupProc = ObjPtr(p.Menu): Exit Function           ' MN_GETHMENU
        End Select
    End If
    PopupProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
End Function

Private Sub PaintPopup(ByVal P As MenuPane, ByVal Dc As LongLong)
    Dim r(0 To 3) As Long, k As Long
    If ProjectStyled <> 0 Then mLook = WindowLook(Win32.GetAncestor(mOwner, 2))
    Win32.GetClientRect P.Window, VarPtr(r(0))
    MenuFill Dc, 0, 0, r(2), r(3), 4                                  ' COLOR_MENU
    If mLook = LOOK_CLASSIC Then Win32.FrameRect Dc, VarPtr(r(0)), Win32.GetSysColorBrush(16) Else LookFrame Dc, r, LookColor(mLook, LC_MENULINE)
    If P.Edge > MenuEdge() Then                                       ' it can be scrolled
        MenuMark Dc, IIf(P.Skip > 0, 4, 6), MenuEdge() + Win32.GetSystemMetrics(71), MenuEdge(), Win32.GetSystemMetrics(71), P.Edge - MenuEdge(), 7
        MenuMark Dc, IIf(P.Skip < P.Menu.High - P.Room, 5, 7), MenuEdge() + Win32.GetSystemMetrics(71), _
            P.Edge + P.Room, Win32.GetSystemMetrics(71), P.Edge - MenuEdge(), 7
    End If
    k = Win32.SaveDC(Dc)
    Win32.IntersectClipRect Dc, 0, P.Edge, r(2), P.Edge + P.Room
    P.Menu.Paint Dc, MenuEdge(), P.Edge - P.Skip, P.Chosen, mKeys Or MenuLetters
    Win32.RestoreDC Dc, k
    mLook = LOOK_CLASSIC
End Sub

' A system color as the menu that is drawn has it. (With today's look the light edge behind a gray text is not to be seen.)
Private Function MenuColor(ByVal Color As Long) As Long
    If mLook <> LOOK_CLASSIC Then
        Select Case Color
        Case 4, 20, 30: MenuColor = LookColor(mLook, LC_MENU): Exit Function
        Case 7, 14: MenuColor = LookColor(mLook, LC_TEXT): Exit Function
        Case 13, 29: MenuColor = LookColor(mLook, LC_MENULIT): Exit Function
        Case 16, 17: MenuColor = LookColor(mLook, LC_MENUOFF): Exit Function
        End Select
    End If
    MenuColor = Win32.GetSysColor(Color)
End Function

' The measures of a menu, from the system's sizes and the menu font.

' From a popup's border to its items.
Public Function MenuEdge() As Long
    MenuEdge = 3
End Function

Public Function MenuLineHigh() As Long
    MenuLineHigh = Win32.GetSystemMetrics(55)                         ' SM_CYMENUSIZE
End Function

' The mean width of the menu font's letters.
Public Function MenuUnit() As Long
    Dim dc As LongLong, t(0 To 14) As Long, old As LongLong, font As LongLong
    dc = Win32.GetDC(0)
    font = MenuFont(False, False)
    old = Win32.SelectObject(dc, font)
    Win32.GetTextMetricsW dc, VarPtr(t(0))
    Win32.SelectObject dc, old
    Win32.DeleteObject font
    Win32.ReleaseDC 0, dc
    MenuUnit = t(5)
End Function

' The system's menu font. Hard: letters without gray pixels, as Windows draws gray items.
Public Function MenuFont(ByVal Bold As Boolean, ByVal Hard As Boolean) As LongLong
    MenuFont = SystemFont(56, Bold, Hard)                             ' lfMenuFont
End Function

' One of the fonts in NONCLIENTMETRICSW; At: how many Longs it stands from the start.
Public Function SystemFont(ByVal At As Long, ByVal Bold As Boolean, ByVal Hard As Boolean) As LongLong
    Dim n(0 To 125) As Long, p As LongLong
    n(0) = 504
    Win32.SystemParametersInfoW 41, 504, VarPtr(n(0)), 0              ' SPI_GETNONCLIENTMETRICS
    p = VarPtr(n(At))                                                 ' a LOGFONTW
    SystemFont = Win32.CreateFontW(n(At), n(At + 1), n(At + 2), n(At + 3), IIf(Bold, 700, n(At + 4)), MemByte(p + 20), MemByte(p + 21), _
        MemByte(p + 22), MemByte(p + 23), MemByte(p + 24), MemByte(p + 25), IIf(Hard, 3, MemByte(p + 26)), MemByte(p + 27), p + 28)
End Function

Public Function MenuTextWide(ByVal Dc As LongLong, ByVal It As MenuItem, ByVal Text As String) As Long
    Dim old As LongLong, font As LongLong
    If Len(Text) = 0 Then Exit Function
    font = MenuFont((It.State And &H1000) <> 0, False)
    old = Win32.SelectObject(Dc, font)
    MenuTextWide = Extent(Dc, Plain(Text, 0))
    Win32.SelectObject Dc, old
    Win32.DeleteObject font
End Function

Private Function Extent(ByVal Dc As LongLong, ByVal Text As String) As Long
    Dim z(0 To 1) As Long
    If Len(Text) > 0 Then Win32.GetTextExtentPoint32W Dc, StrPtr(Text), Len(Text), VarPtr(z(0))
    Extent = z(0)
End Function

' A text without the & of its letter, and && as one; At becomes the place of the last letter with one, 0 for none.
Private Function Plain(ByVal Text As String, ByRef At As Long) As String
    Dim i As Long
    At = 0
    i = InStr(Text, "&")
    Do While i > 0
        Text = Left$(Text, i - 1) & Mid$(Text, i + 1)
        If Mid$(Text, i, 1) <> "&" And i <= Len(Text) Then At = i
        i = InStr(i + 1, Text, "&")
    Loop
    Plain = Text
End Function

Public Sub MenuFill(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Color As Long)
    Dim r(0 To 3) As Long
    If mLook <> LOOK_CLASSIC Then LookFill Dc, X, Y, X + Wide, Y + High, MenuColor(Color): Exit Sub
    r(0) = X: r(1) = Y: r(2) = X + Wide: r(3) = Y + High
    Win32.FillRect Dc, VarPtr(r(0)), Win32.GetSysColorBrush(Color)
End Sub

' The bar behind the chosen item: COLOR_MENUHILIGHT with a border of COLOR_HIGHLIGHT.
Public Sub MenuBox(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long)
    MenuFill Dc, X, Y, Wide, High, 13
    MenuFill Dc, X + 1, Y + 1, Wide - 2, High - 2, 29
End Sub

' Text in the middle of a line, from X on. Hard: without gray pixels. FromRight: it ends at X and goes from right to left.
Public Sub MenuWrite(ByVal Dc As LongLong, ByVal Text As String, ByVal X As Long, ByVal Y As Long, ByVal High As Long, ByVal Ink As Long, _
        ByVal Hard As Boolean, ByVal WithKeys As Boolean, ByVal Bold As Boolean, Optional ByVal FromRight As Boolean)
    Dim t(0 To 14) As Long, old As LongLong, font As LongLong, at As Long, align As Long
    If Len(Text) = 0 Then Exit Sub
    Text = Plain(Text, at)
    font = MenuFont(Bold, Hard)
    old = Win32.SelectObject(Dc, font)
    Win32.SetBkMode Dc, 1
    Win32.SetTextColor Dc, MenuColor(Ink)
    Win32.GetTextMetricsW Dc, VarPtr(t(0))
    Y = Y + (High - 1 - t(0)) \ 2
    If FromRight Then X = X - Extent(Dc, Text): align = Win32.SetTextAlign(Dc, 256)               ' TA_RTLREADING
    Win32.TextOutW Dc, X, Y, StrPtr(Text), Len(Text)
    If WithKeys And at > 0 Then MenuFill Dc, X + PlaceOfChar(Dc, StrPtr(Text), Len(Text), at - 1), Y + t(1) + 1, Extent(Dc, Mid$(Text, at, 1)), 1, Ink
    If FromRight Then align = Win32.SetTextAlign(Dc, align)
    Win32.SelectObject Dc, old
    Win32.DeleteObject font
End Sub

' A sign in a field Wide x High: 1 a check mark, 2 a dot, 3 the arrow of a menu under an item, 4 and 5 the arrows up and down of a menu that is
' higher than the screen, 6 and 7 these when there is nothing more; 8 to 11 the signs of a window's own menu: close, restore, maximize, minimize;
' 12 to 14 those of the buttons in the bar: close, restore, minimize; 15 the arrow 3 to the left.
Public Sub MenuMark(ByVal Dc As LongLong, ByVal Which As Long, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, _
        ByVal Ink As Long)
    Select Case Which
    Case 1: DrawCheck Dc, X + Wide \ 3, Y + (High - Wide * 7 \ 15 + 1) \ 2, Wide * 7 \ 15, Ink
    Case 2: DrawDot Dc, X + Wide * 6 \ 15, Y + (High - Wide * 6 \ 15 + 1) \ 2 - 1, Wide * 6 \ 15, Ink
    Case 3, 15
        X = X + Wide * 4 \ 15
        If Which = 15 Then X = X + Wide - 2 * (Wide * 4 \ 15) - 1
        DrawArrow Dc, X, Y + (High - Wide * 7 \ 15 + 1) \ 2 - 1, Wide * 4 \ 15, IIf(Which = 15, -1, 1), Ink
    Case 4: DrawRoof Dc, X + Wide \ 5, Y + High \ 2 - 3, Wide * 5 \ 15, 1, Ink
    Case 5: DrawRoof Dc, X + Wide \ 5, Y + High \ 2 - 1, Wide * 5 \ 15, -1, Ink
    Case 6: MenuMark Dc, 4, X + 1, Y + 1, Wide, High, 20: MenuMark Dc, 4, X, Y, Wide, High, 16
    Case 7: MenuMark Dc, 5, X + 1, Y + 1, Wide, High, 20: MenuMark Dc, 5, X, Y, Wide, High, 16
    Case 8: DrawClose Dc, X + 5, Y + 6, 9, Ink
    Case 9: DrawBack Dc, X + 6, Y + 5, 9, 7, 3, 4, Ink: DrawWindow Dc, X + 3, Y + 9, 9, 7, Ink
    Case 10: DrawWindow Dc, X + 3, Y + 5, 11, 11, Ink
    Case 11: MenuFill Dc, X + 4, Y + 14, 8, 2, Ink
    Case 12: DrawClose Dc, X + 4, Y + 3, 8, Ink
    Case 13: DrawBack Dc, X + 5, Y + 3, 7, 6, 2, 3, Ink: DrawWindow Dc, X + 3, Y + 6, 7, 6, Ink
    Case 14: MenuFill Dc, X + 4, Y + 10, 7, 2, Ink
    End Select
End Sub

' A cross with strokes 3 pixels wide, cut at the sides.
Private Sub DrawClose(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Size As Long, ByVal Ink As Long)
    Dim i As Long, a As Long, b As Long
    For i = 0 To Size - 1
        a = IIf(i > 0, i - 1, 0): b = IIf(i < Size - 2, i + 1, Size - 1)
        MenuFill Dc, X + a, Y + i, b - a + 1, 1, Ink
        MenuFill Dc, X + Size - 1 - b, Y + i, b - a + 1, 1, Ink
    Next
End Sub

' A small window: a line around, thicker at the top.
Private Sub DrawWindow(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Ink As Long)
    MenuFill Dc, X, Y, Wide, 2, Ink
    MenuFill Dc, X, Y + High - 1, Wide, 1, Ink
    MenuFill Dc, X, Y, 1, High, Ink
    MenuFill Dc, X + Wide - 1, Y, 1, High, Ink
End Sub

' What is seen of a small window behind another one, which stands Dx to the left and Dy lower.
Private Sub DrawBack(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Dx As Long, _
        ByVal Dy As Long, ByVal Ink As Long)
    MenuFill Dc, X, Y, Wide, 2, Ink
    MenuFill Dc, X, Y, 1, Dy, Ink
    MenuFill Dc, X + Wide - 1, Y, 1, High, Ink
    MenuFill Dc, X + Wide - Dx, Y + High - 1, Dx, 1, Ink
End Sub

' Size x Size: down for a third of it, then up, with strokes of 3/7.
Private Sub DrawCheck(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Size As Long, ByVal Ink As Long)
    Dim i As Long, low As Long, thick As Long
    low = (Size - 1) \ 3
    thick = Size * 3 \ 7
    For i = 0 To Size - 1
        MenuFill Dc, X + i, Y + Size - thick - Abs(i - low), 1, thick, Ink
    Next
End Sub

Private Sub DrawDot(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Size As Long, ByVal Ink As Long)
    Dim i As Long, cut As Long, r As Double, d As Double
    r = Size / 2
    For i = 0 To Size - 1
        d = i + 0.5 - r
        cut = Int(r - Sqr(r * r - d * d) + 0.5)
        MenuFill Dc, X + cut, Y + i, Size - 2 * cut, 1, Ink
    Next
End Sub

' Its high side stands at X, its point on the side Way.
Private Sub DrawArrow(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Size As Long, ByVal Way As Long, ByVal Ink As Long)
    Dim i As Long
    For i = 0 To Size - 1
        MenuFill Dc, X + i * Way, Y + i, 1, 2 * (Size - i) - 1, Ink
    Next
End Sub

' A triangle Size high, Way 1 with its top up, -1 down.
Private Sub DrawRoof(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Size As Long, ByVal Way As Long, ByVal Ink As Long)
    Dim i As Long
    For i = 0 To Size - 1
        MenuFill Dc, X + Size - 1 - i, Y + IIf(Way > 0, i, Size - 1 - i), 2 * i + 1, 1, Ink
    Next
End Sub

' ---------------------------------------------------------------- opening and closing

Public Function TrackPopupMenu(ByVal hMenu As LongPtr, ByVal uFlags As Long, ByVal X As Long, ByVal Y As Long, ByVal nReserved As Long, _
        ByVal hWnd As LongPtr, ByVal prcRect As LongPtr) As Long
    Dim m As MenuData
    Set m = MenuAt(hMenu)
    If m Is Nothing Or mOwner <> 0 Then Exit Function
    Begin hWnd, uFlags
    mKeys = Win32.GetKeyState(93) < 0 Or Win32.GetKeyState(121) < 0   ' the menu key, Shift and F10
    mPressed = Win32.GetKeyState(IIf((uFlags And 2) <> 0, 2, 1)) < 0
    mHeld = mPressed
    Tell &H211, 1, 0                                                  ' WM_ENTERMENULOOP
    Tell &H116, hMenu, 0                                              ' WM_INITMENU
    Tell &H117, hMenu, IIf(m.IsSystem, 65536, 0)                     ' WM_INITMENUPOPUP
    If mOwner <> 0 And Not mDone Then
        m.LayOut
        If m.Count > 0 Then
            OpenPane m, X, X, Y, NOWHERE, IIf((uFlags And 48) = 0, Y, NOWHERE)
            If (uFlags And BY_KEY) <> 0 Then ChooseItem mLast, 0
            RunLoop
        End If
    End If
    Finish 1
    If (uFlags And &H100) <> 0 Then                                   ' TPM_RETURNCMD
        TrackPopupMenu = mAnswer
    Else
        If mAnswer <> 0 Then TrackPopupMenu = Win32.PostMessageW(hWnd, 273, mAnswer, 0)
        TrackPopupMenu = 1
    End If
End Function

' The bar of a window is used, until something is chosen: with the mouse at X, Y, or with keys (Letter: that of a title, 0 for none,
' -1 to -4: see MenuBarFrom).
Private Sub UseBar(ByVal hWnd As LongLong, ByVal ByMouse As Boolean, ByVal X As Long, ByVal Y As Long, ByVal Letter As Long)
    Dim m As MenuData, r As Long
    Set m = MenuAt(GetMenu(hWnd))
    If m Is Nothing Or mOwner <> 0 Then Exit Sub
    If m.Count = 0 Then Exit Sub
    Begin hWnd, 0
    mKeys = Not ByMouse
    Tell &H211, 0, 0
    Tell &H116, ObjPtr(m), 0
    Set mTop = New MenuPane
    Set mTop.Menu = m
    Set mLast = mTop
    If mKeys Then RedrawBar hWnd
    If mDone Then
    ElseIf ByMouse Then
        ButtonDown X, Y
    ElseIf Letter = 0 Then
        ChooseItem mTop, 0
    ElseIf Letter < 0 Then
        r = 0
        If (-1 - Letter And 1) <> 0 Then
            r = m.Count - 1
            Do While r > 0 And m.Item(r).IsButton: r = r - 1: Loop
        End If
        ChooseItem mTop, r
        If Letter < -2 And Not mDone Then OpenUnder mTop, r, True
    Else
        LetterKey Letter
    End If
    If Not mDone Then RunLoop
    Finish 0
    If mAnswer <> 0 Then r = Win32.PostMessageW(hWnd, 273, mAnswer, 0)
End Sub

Private Sub Begin(ByVal hWnd As LongLong, ByVal Flags As Long)
    Dim p(0 To 1) As Long
    mOwner = hWnd
    mFlags = Flags
    MenuEndKey = 0
    mDone = False: mAnswer = 0: mByMouse = False: mPressed = False: mHeld = False: mToggle = False
    mKeys = False: mCancelled = False: mOpens = False
    Win32.GetCursorPos VarPtr(p(0))
    mX = p(0): mY = p(1)                                              ' (a mouse that rests chooses nothing, also where a menu comes up)
    Win32.SetCapture hWnd
    Win32.SetCursor Win32.LoadCursorW(0, 32512)
End Sub

' All popups go, and the window is told that it is over.
Private Sub Finish(ByVal IsTrack As Long)
    Dim hWnd As LongLong
    hWnd = mOwner
    mDone = True
    If mCancelled And Win32.GetCapture() = hWnd Then Win32.ReleaseCapture
    Do Until mLast Is Nothing
        If mLast.IsBar Then Exit Do
        If mLast.Above Is Nothing And Win32.GetCapture() = hWnd Then Win32.ReleaseCapture
        ClosePane
    Loop
    If Win32.GetCapture() = hWnd Then Win32.ReleaseCapture
    If Not mTop Is Nothing Then If mTop.IsBar Then mTop.Menu.Selected = -1
    Set mTop = Nothing: Set mLast = Nothing
    If mKeys Or IsTrack = 0 Then mKeys = False: RedrawBar hWnd
    Tell &H11F, &HFFFF0000^, 0                                        ' WM_MENUSELECT: closed
    Tell &H212, IsTrack, 0                                            ' WM_EXITMENULOOP
    mOwner = 0
End Sub

' An open menu is to go: another program is used.
Public Sub MenuCancel()
    mDone = True: mCancelled = True
End Sub

Private Sub Tell(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong)
    If (mFlags And 128) <> 0 Then                                     ' TPM_NONOTIFY
        If Msg <> &H11F And Msg <> &H121 And Msg <> &H53 And (Msg <> &H125 Or mLast Is Nothing) Then Exit Sub
    End If
    Win32.SendMessageW mOwner, Msg, W, L
End Sub

' A popup window for a menu whose items have their places. One that finds no room below Y or right of X stands above Y1 or left of X1;
' NOWHERE: it is moved
' just as far as it must. MidX: it is on that screen.
Private Sub OpenPane(ByVal Menu As MenuData, ByVal MidX As Long, ByVal X As Long, ByVal Y As Long, ByVal X1 As Long, ByVal Y1 As Long)
    Dim p As MenuPane, w As Long, h As Long, s(0 To 9) As Long, k As Long
    Set p = New MenuPane
    Set p.Menu = Menu
    Set p.Above = mLast
    ScreenAt MidX, Y, s
    p.Fit s(4) - s(2) - 2 * MenuEdge()
    w = Menu.Wide + 2 * MenuEdge(): h = p.Room + 2 * p.Edge
    k = 1
    If mLast Is Nothing And X >= s(5) And X < s(7) And Y >= s(6) And Y < s(8) Then k = 5
    If mLast Is Nothing Then
        If (mFlags And 4) <> 0 Then X = X - w \ 2
        If (mFlags And 8) <> 0 Then X = X - w
        If (mFlags And 16) <> 0 Then Y = Y - h \ 2
        If (mFlags And 32) <> 0 Then Y = Y - h
    End If
    If X + w > s(k + 2) Then X = IIf(X1 = NOWHERE, s(k + 2), X1) - w
    If X < s(k) Then X = s(k)
    If Y + h > s(k + 3) Then
        If Y1 <> NOWHERE Then Y = Y1 - h
        If Y1 = NOWHERE Or Y < s(k + 1) Or Y + h > s(k + 3) Then Y = s(k + 3) - h
    End If
    If Y < s(k + 1) Then Y = s(k + 1)
    ' WS_EX_NOACTIVATE, TOPMOST, TOOLWINDOW; WS_POPUP
    p.Window = Win32.CreateWindowExW(&H8000088, PopupClass(), 0, &H80000000, X, Y, w, h, mOwner, 0, SysInstance(), 0)
    Set mLast = p
    If mTop Is Nothing Then Set mTop = p
    Win32.SetWindowPos p.Window, -1, 0, 0, 0, 0, 83                   ' HWND_TOPMOST; SWP_SHOWWINDOW, NOACTIVATE, NOMOVE, NOSIZE
End Sub

' The menu M has changed (MenuPane.Changed): if it is open, its window follows before the next message, or when it is painted.
Private Sub Touched(ByVal M As MenuData, ByVal At As Long, ByVal By As Long)
    Dim p As MenuPane, was As Long
    Set p = mLast
    Do Until p Is Nothing
        If p.Menu Is M Then Exit Do
        Set p = p.Above
    Loop
    If p Is Nothing Then Exit Sub
    was = p.OpenAt
    p.Changed At, By
    If was >= 0 And p.OpenAt < 0 Then CloseTo p
    If p.IsBar Then M.Selected = p.Chosen Else Win32.InvalidateRect p.Window, 0, 0
End Sub

' The open menus that have changed: the items get their places and the window its size. It stays where it is if the screen has room for that.
' One with a submenu open that needs another size: all menus close, as on Windows.
Private Sub Settle()
    Dim p As MenuPane, r(0 To 3) As Long, s(0 To 9) As Long, w As Long, h As Long
    Set p = mLast
    Do Until p Is Nothing
        If p.Stale Then
            p.Stale = False
            If Not p.IsBar Then
                p.Menu.LayOut
                Win32.GetWindowRect p.Window, VarPtr(r(0))
                ScreenAt r(0), r(1), s
                p.Fit s(4) - s(2) - 2 * MenuEdge()
                w = p.Menu.Wide + 2 * MenuEdge(): h = p.Room + 2 * p.Edge
                If Not p Is mLast And (w > r(2) - r(0) Or h <> r(3) - r(1)) Then mDone = True
                If r(0) + w > s(3) Then r(0) = s(3) - w
                If r(0) < s(1) Then r(0) = s(1)
                If r(1) + h > s(4) Then r(1) = s(4) - h
                If r(1) < s(2) Then r(1) = s(2)
                Win32.SetWindowPos p.Window, 0, r(0), r(1), w, h, 20     ' SWP_NOZORDER, NOACTIVATE
                Win32.InvalidateRect p.Window, 0, 0
            End If
        End If
        Set p = p.Above
    Loop
End Sub

' MONITORINFO of the screen at a place: the screen at 1 to 4, without the task bar at 5 to 8.
Private Sub ScreenAt(ByVal X As Long, ByVal Y As Long, S() As Long)
    S(0) = 40
    Win32.GetMonitorInfoW Win32.MonitorFromPoint((X And &HFFFFFFFF^) Or Y * 4294967296^, 2), VarPtr(S(0))      ' MONITOR_DEFAULTTONEAREST
End Sub

' The innermost popup goes.
Private Sub ClosePane()
    Dim p As MenuPane
    Set p = mLast
    Set mLast = p.Above
    If p Is mTop Then Set mTop = Nothing
    If Not mLast Is Nothing Then mLast.OpenAt = -1
    Win32.DestroyWindow p.Window
    Tell &H125, ObjPtr(p.Menu), 0                                     ' WM_UNINITMENUPOPUP
    If Not mDone Then If mLast.Chosen >= 0 Then TellChoice mLast
End Sub

Private Sub CloseTo(ByVal P As MenuPane)
    Do Until mLast Is P
        ClosePane
    Loop
End Sub

' The menu under the item At of P opens; ByKey: with its first item chosen.
Private Sub OpenUnder(ByVal P As MenuPane, ByVal At As Long, ByVal ByKey As Boolean)
    Dim it As MenuItem, m As MenuData, r(0 To 3) As Long, i As Long
    Set it = P.Menu.Item(At)
    If it Is Nothing Then Exit Sub
    If P.Window <> 0 Then Win32.KillTimer P.Window, 1
    CloseTo P
    Set m = MenuAt(it.Under)
    If m Is Nothing Then Exit Sub
    Tell &H117, it.Under, At
    Set m = MenuAt(it.Under)
    If mDone Or m Is Nothing Then Exit Sub
    Settle
    At = P.Menu.PlaceOf(it)                                           ' (the program may have changed this menu too)
    If At < 0 Then Tell &H125, it.Under, 0: Exit Sub
    If it.IsGray Or m.Count = 0 Then Tell &H125, it.Under, 0: Exit Sub
    If P.IsBar Then mOpens = True
    m.LayOut
    ItemPlace P, it, r
    i = (r(0) + r(2)) \ 2
    If P.IsBar Then OpenPane m, i, r(0), r(3), NOWHERE, r(1) Else OpenPane m, i, r(2) - MenuEdge(), r(1) - MenuEdge(), r(0), r(3) + MenuEdge()
    P.OpenAt = At
    If ByKey Then ChooseItem mLast, 0
End Sub

' An item's place on the screen.
Private Sub ItemPlace(ByVal P As MenuPane, ByVal It As MenuItem, R() As Long)
    Dim o(0 To 3) As Long, edge As Long
    If P.IsBar Then BarPlace mOwner, o Else Win32.GetWindowRect P.Window, VarPtr(o(0)): edge = MenuEdge()
    R(0) = o(0) + It.X + edge: R(1) = o(1) + It.Y + P.Edge - P.Skip
    R(2) = R(0) + It.Wide: R(3) = R(1) + It.High
End Sub

Public Function GetMenuItemRect(ByVal hWnd As LongPtr, ByVal hMenu As LongPtr, ByVal uItem As Long, ByVal lprcItem As LongPtr) As Long
    Dim p As MenuPane, m As MenuData, r(0 To 3) As Long
    Set m = MenuAt(hMenu)
    If m Is Nothing Then Exit Function
    If m.Item(uItem) Is Nothing Then Exit Function
    Set p = mLast
    Do Until p Is Nothing
        If p.Menu Is m Then Exit Do
        Set p = p.Above
    Loop
    Settle
    If p Is Nothing Then
        If GetMenu(hWnd) <> hMenu Then Exit Function
        BarPlace hWnd, r
        r(0) = r(0) + m.Item(uItem).X: r(1) = r(1) + m.Item(uItem).Y
        r(2) = r(0) + m.Item(uItem).Wide: r(3) = r(1) + m.Item(uItem).High
    Else
        ItemPlace p, m.Item(uItem), r
    End If
    MemCopy lprcItem, VarPtr(r(0)), 16
    GetMenuItemRect = 1
End Function

' ---------------------------------------------------------------- choosing

Private Sub ChooseItem(ByVal P As MenuPane, ByVal At As Long)
    If P.Chosen = At Then Exit Sub
    If At = -1 And Not P.ByMouse Then Exit Sub                         ' (what a key chose stays when the mouse is elsewhere)
    If P.Chosen < -1 Then Tell &H11F, 0, 0                            ' (an arrow of a menu higher than the screen)
    P.Chosen = At
    P.ByMouse = mByMouse
    If P.IsBar Then P.Menu.Selected = At: RedrawBar mOwner Else Win32.InvalidateRect P.Window, 0, 0
    If At < -1 Then
        Tell &H11F, 0, 0
        Win32.SetTimer P.Window, 3, 100, 0
    ElseIf At >= 0 Then
        If Not P.IsBar Then P.Show At
        TellChoice P
    ElseIf Not P.Above Is Nothing Then
        TellChoice P.Above
    End If
End Sub

Private Sub TellChoice(ByVal P As MenuPane)
    Dim it As MenuItem, w As LongLong
    Set it = P.Menu.Item(P.Chosen)
    If it Is Nothing Then Exit Sub
    w = (it.Kind And &HB64) Or (it.State And &H8B)
    If Not it.IsLine Then w = w Or 128                                ' MF_HILITE
    If mByMouse Then w = w Or &H8000&
    If P.Menu.IsSystem Then w = w Or &H2000
    If it.Under <> 0 Then
        w = (w Or 16) * 65536 + P.Chosen
    Else
        w = w * 65536 + (it.Id And 65535)
    End If
    Tell &H11F, w, ObjPtr(P.Menu)                                     ' WM_MENUSELECT
End Sub

' The chosen item is used: its menu opens, or it is what the user wants. (Enter on a gray one closes all.)
Private Sub UseItem(ByVal P As MenuPane, ByVal ByKey As Boolean)
    Dim it As MenuItem
    Set it = P.Menu.Item(P.Chosen)
    If it Is Nothing Then Exit Sub
    If ByKey And it.IsGray Then
        mDone = True
    ElseIf it.Under <> 0 Then
        If P.OpenAt <> P.Chosen Then OpenUnder P, P.Chosen, ByKey
    Else
        Accept it
    End If
End Sub

Private Sub Accept(ByVal It As MenuItem)
    If It.IsGray Then Exit Sub
    mAnswer = It.Id And 65535
    mDone = True
End Sub

Private Function DefaultOf(ByVal M As MenuData) As MenuItem
    Dim i As Long
    If M Is Nothing Then Exit Function
    For i = 0 To M.Count - 1
        If (M.Item(i).State And &H1000) <> 0 Then Set DefaultOf = M.Item(i): Exit Function
    Next
End Function

' ---------------------------------------------------------------- the loop

Private Sub RunLoop()
    Dim msg(0 To 5) As LongLong, idle As Boolean, n As Long, r As Long    ' MSG: window at 0, message at 8, wParam at 16, lParam at 24
    Dim found As Boolean
    Do Until mDone
        Settle
        found = Win32.PeekMessageW(VarPtr(msg(0)), 0, 0, 0, 0) <> 0
        If mDone Or Win32.GetCapture() <> mOwner Then
            mDone = True                                              ' (looking may do that: a signal unloads the forms, another program is used)
        ElseIf found Then
            idle = False
            n = msg(1) And &HFFFFFFFF^
            If IsBeside(msg(0), n, msg(3)) Then mDone = True: Exit Do      ' (the click stays for what is there)
            Win32.PeekMessageW VarPtr(msg(0)), 0, n, n, 1
            Select Case n
            Case 256, 260: KeyDown msg(2), n = 260, VarPtr(msg(0))
            Case 257, 261, 77                                         ' (77, WM_KEYF1: F1 is dealt with here)
            Case 258, 262: LetterKey msg(2)
            Case 512 To 515, 516 To 518, &HA0 To &HA6: MouseCame msg(0), n, msg(3), VarPtr(msg(0))
            Case 18: r = Win32.PostMessageW(mOwner, 18, msg(2), 0): mDone = True
            Case Else: Win32.DispatchMessageW VarPtr(msg(0))
            End Select
            If Win32.GetCapture() <> mOwner Then mDone = True
        ElseIf Not idle Then
            idle = True
            If mLast.Window <> 0 Then Win32.UpdateWindow mLast.Window
            Tell &H121, 2, mLast.Window                               ' WM_ENTERIDLE, MSGF_MENU
        Else
            Win32.WaitMessage
        End If
    Loop
End Sub

' A button goes down beside all that is open, or where the bar has no title.
Private Function IsBeside(ByVal hWnd As LongLong, ByVal Msg As Long, ByVal L As LongLong) As Boolean
    Dim p(0 To 1) As Long, m As MenuPane
    If Msg <> 513 And Msg <> 516 And Msg <> 161 And Msg <> 164 Then Exit Function
    MousePlace hWnd, Msg, L, p
    Set m = PaneAt(p(0), p(1))
    If m Is Nothing Then
        IsBeside = True
    ElseIf m.IsBar Then
        IsBeside = PlaceAt(m, p(0), p(1)) < 0
    End If
End Function

' Where a mouse message happens on the screen.
Private Sub MousePlace(ByVal hWnd As LongLong, ByVal Msg As Long, ByVal L As LongLong, P() As Long)
    P(0) = PlaceIn(L, 0): P(1) = PlaceIn(L, 16)
    If Msg >= 512 Then Win32.ClientToScreen hWnd, VarPtr(P(0))
End Sub

' A mouse message, of the window that has the mouse or of the frame around it. Place: its MSG.
Private Sub MouseCame(ByVal hWnd As LongLong, ByVal Msg As Long, ByVal L As LongLong, ByVal Place As LongLong)
    Dim p(0 To 1) As Long
    MousePlace hWnd, Msg, L, p
    If Msg < 512 Then Msg = Msg + 352
    If Msg = 512 And p(0) = mX And p(1) = mY Then Exit Sub
    mByMouse = True
    Select Case Msg
    Case 512: MouseMoved p(0), p(1)
    Case 513: ButtonDown p(0), p(1)
    Case 514: ButtonUp p(0), p(1)
    Case 515: DoubleClick p(0), p(1)
    Case 516: If (mFlags And 2) <> 0 Then ButtonDown p(0), p(1)
    Case 518: If (mFlags And 2) <> 0 Or PaneAt(p(0), p(1)) Is Nothing Then DoubleClick p(0), p(1)
    Case 517: If (mFlags And 2) <> 0 Then ButtonUp p(0), p(1) Else RightUp Place
    End Select
    mX = p(0): mY = p(1)
End Sub

' The open menu at a place of the screen, Nothing for none.
Private Function PaneAt(ByVal X As Long, ByVal Y As Long) As MenuPane
    Dim p As MenuPane, r(0 To 3) As Long
    Set p = mLast
    Do Until p Is Nothing
        If p.IsBar Then BarPlace mOwner, r Else Win32.GetWindowRect p.Window, VarPtr(r(0))
        If X >= r(0) And X < r(2) And Y >= r(1) And Y < r(3) Then Exit Do
        Set p = p.Above
    Loop
    Set PaneAt = p
End Function

Private Function PlaceAt(ByVal P As MenuPane, ByVal X As Long, ByVal Y As Long) As Long
    Dim r(0 To 3) As Long
    If P.IsBar Then
        BarPlace mOwner, r
        PlaceAt = P.Menu.ItemAt(X - r(0), Y - r(1))
        If PlaceAt >= 0 Then If P.Menu.Item(PlaceAt).IsButton Then PlaceAt = -1
    Else
        Win32.GetWindowRect P.Window, VarPtr(r(0))
        PlaceAt = P.PlaceAt(X - r(0) - MenuEdge(), Y - r(1))
    End If
End Function

Private Sub MouseMoved(ByVal X As Long, ByVal Y As Long)
    Dim p As MenuPane, at As Long
    Set p = PaneAt(X, Y)
    at = -1
    If Not p Is Nothing Then at = PlaceAt(p, X, Y)
    If p Is Nothing Then
        ChooseItem mLast, -1
    ElseIf p.IsBar Then
        If at < 0 Then ChooseItem mLast, -1: Exit Sub
        If at = p.Chosen Then
            p.ByMouse = True
            BackTo p
            Exit Sub
        End If
        If mLast Is p And Not mOpens Then ChooseItem p, at: Exit Sub
        CloseTo p
        ChooseItem p, at
        If Not p.Menu.Item(at).IsGray Then OpenUnder p, at, False
    Else
        MovedIn p, at
    End If
End Sub

' The mouse is on the item of P whose menu is open: nothing in its menu is chosen, or what is open under that goes.
Private Sub BackTo(ByVal P As MenuPane)
    If mLast Is P Then Exit Sub
    If mLast.Above Is P Then mLast.ByMouse = True: ChooseItem mLast, -1: Exit Sub
    Do Until mLast.Above Is P: ClosePane: Loop
    TellChoice P
End Sub

' The mouse is on the item At of a popup, -1 for none.
Private Sub MovedIn(ByVal P As MenuPane, ByVal At As Long)
    Dim it As MenuItem
    P.ByMouse = True: mLast.ByMouse = True
    If Not p.Above Is Nothing Then
        Win32.KillTimer p.Above.Window, 2
        If p.Above.Chosen <> p.Above.OpenAt Then ChooseItem p.Above, p.Above.OpenAt
    End If
    If at = p.Chosen Then Exit Sub
    ChooseItem p, at
    Win32.KillTimer p.Window, 1
    Win32.KillTimer p.Window, 2
    Set it = p.Menu.Item(at)
    If p.OpenAt = at Then Exit Sub
    If Not it Is Nothing Then If it.Under <> 0 Then Win32.SetTimer p.Window, 1, 400, 0: Exit Sub
    If p.OpenAt >= 0 Then Win32.SetTimer p.Window, 2, 400, 0
End Sub

' The mouse rested: 1 the menu under the item opens, 2 the open one goes, 3 the items move on while it is on an arrow.
Private Sub TimeCame(ByVal P As MenuPane, ByVal Which As Long)
    If Which = 3 Then If ScrollPane(P) Then Exit Sub
    Win32.KillTimer P.Window, Which
    If Which = 2 Then CloseTo P
    If Which = 1 Then OpenUnder P, P.Chosen, False
End Sub

' One item further: False when the mouse is not on an arrow or there is no more.
Private Function ScrollPane(ByVal P As MenuPane) As Boolean
    Dim old As Long
    old = P.Skip
    If P.Chosen < -1 Then P.Move IIf(P.Chosen = -2, -1, 1)
    ScrollPane = (P.Skip <> old)
    If ScrollPane Then Win32.InvalidateRect P.Window, 0, 0
End Function

Private Sub ButtonDown(ByVal X As Long, ByVal Y As Long)
    Dim p As MenuPane, at As Long, before As Long
    Set p = PaneAt(X, Y)
    mPressed = True
    at = PlaceAt(p, X, Y)
    If at < 0 Then
        If at < -1 Then ChooseItem p, at: ScrollPane p
        Exit Sub
    End If
    before = p.Chosen
    If p.OpenAt = at Then BackTo p Else If p.IsBar Then CloseTo p
    ChooseItem p, at
    p.ByMouse = True
    If p.OpenAt <> at Then CloseTo p
    mToggle = (p.IsBar And p.OpenAt = at)
    If p.OpenAt <> at And (before = at Or Not p.Menu.Item(at).IsGray) Then OpenUnder p, at, False
End Sub

' An item is used at once; one with a menu stands for the bold item in that.
Private Sub DoubleClick(ByVal X As Long, ByVal Y As Long)
    Dim p As MenuPane, it As MenuItem
    Set p = PaneAt(X, Y)
    If p Is Nothing Then mDone = True: Exit Sub
    Set it = p.Menu.Item(PlaceAt(p, X, Y))
    Do Until it Is Nothing
        If it.Under = 0 Then Accept it
        If it.Under = 0 Or it.IsGray Then Exit Do
        Set it = DefaultOf(MenuAt(it.Under))
    Loop
End Sub

' The right button where it chooses nothing: the window may show a menu of the item, and gets the message too.
Private Sub RightUp(ByVal Place As LongLong)
    If mLast.Chosen >= 0 And Not mLast.IsBar Then Tell &H122, mLast.Chosen, ObjPtr(mLast.Menu)      ' WM_MENURBUTTONUP
    Win32.DispatchMessageW Place
End Sub

Private Sub ButtonUp(ByVal X As Long, ByVal Y As Long)
    Dim p As MenuPane, at As Long, it As MenuItem
    Set p = PaneAt(X, Y)
    If Not mPressed Then Exit Sub
    If p Is Nothing Then mDone = Not mHeld: mPressed = False: mHeld = False: Exit Sub
    at = PlaceAt(p, X, Y)
    Set it = p.Menu.Item(at)
    If Not it Is Nothing Then
        If it.Under = 0 Then
            UseItem p, False
        ElseIf mToggle And p.IsBar And at = p.OpenAt Then
            mDone = True
        ElseIf p.OpenAt <> at And Not it.IsGray Then
            OpenUnder p, at, False
        End If
    ElseIf p.IsBar Then
        mDone = True
    End If
    mPressed = False: mHeld = False: mToggle = False
End Sub

' ---------------------------------------------------------------- keys

Private Sub KeyDown(ByVal Key As LongLong, ByVal WithAlt As Boolean, ByVal Msg As LongLong)
    If mLast.Window <> 0 Then Win32.KillTimer mLast.Window, 1: Win32.KillTimer mLast.Window, 2
    If Key = 112 Then AskHelp                                         ' F1
    If mPressed Then Exit Sub
    mByMouse = False
    mLast.ByMouse = False
    Select Case Key
    Case 18, 121: mDone = True                                        ' Alt, F10
    Case 27                                                           ' Esc: one menu less
        If mLast.Above Is Nothing Then mDone = True: MenuEndKey = 27 Else ClosePane
        mOpens = False
    Case 13: If mLast.Chosen < 0 Then mDone = True Else UseItem mLast, True
    Case 38: If mLast.IsBar Then OpenUnder mLast, mLast.Chosen, True Else StepTo -1
    Case 40: If mLast.IsBar Then OpenUnder mLast, mLast.Chosen, True Else StepTo 1
    Case 37: SideKey -1
    Case 39: SideKey 1
    Case 9: If mLast.IsBar Then mDone = True Else Win32.TranslateMessage Msg
    Case 112
    Case Else: Win32.TranslateMessage Msg
    End Select
End Sub

Private Sub AskHelp()
    Dim h(0 To 4) As LongLong                                         ' HELPINFO
    If mLast.Chosen < 0 Then Exit Sub
    h(0) = 40 + 2 * 4294967296^: h(1) = mLast.Menu.Item(mLast.Chosen).Id: h(2) = ObjPtr(mLast.Menu)      ' HELPINFO_MENUITEM
    Win32.GetCursorPos VarPtr(h(4))
    Tell &H53, 0, VarPtr(h(0))                                        ' WM_HELP
End Sub

' The next item (-1 for none), from the last to the first and back; lines are left out. (Windows has the window's own menu between the last
' title of a bar and the first: without one it stops there.)
Private Function NextOf(ByVal P As MenuPane, ByVal Way As Long) As Long
    Dim i As Long, n As Long, k As Long, stops As Boolean
    NextOf = -1
    n = P.Menu.Count
    i = P.Chosen
    If P.IsBar Then stops = (Win32.GetWindowLongPtrW(mOwner, -16) And &H80000) = 0       ' WS_SYSMENU
    If stops And i < 0 Then Exit Function
    If i < 0 Then i = IIf(Way < 0, n, -1)
    For k = 1 To n
        i = i + Way
        If stops And (i < 0 Or i >= n) Then Exit Function
        If i < 0 Then i = n - 1
        If i >= n Then i = 0
        If Not P.Menu.Item(i).IsLine And Not P.Menu.Item(i).IsButton Then NextOf = i: Exit Function
    Next
End Function

Private Sub StepTo(ByVal Way As Long)
    Dim i As Long, p As MenuPane
    Set p = mLast.Above
    If mLast.Chosen < 0 And Not p Is Nothing Then ChooseItem p, p.OpenAt ' (the mouse has left that item)
    i = NextOf(mLast, Way)
    If i = mLast.Chosen And (Way < 0 Or mLast.Menu.Count > 1) Then i = -1       ' (from the only one to none, as Windows)
    If i < 0 Then mLast.ByMouse = True
    ChooseItem mLast, i
End Sub

' Left and right: into a menu under the item and out of it, to the next column, to the next title of the bar.
Private Sub SideKey(ByVal Way As Long)
    Dim it As MenuItem, p As MenuPane, i As Long
    If Not mLast.IsBar Then
        Set it = mLast.Menu.Item(mLast.Chosen)
        If Way > 0 And Not it Is Nothing Then
            If it.Under <> 0 Then Set p = mLast: OpenUnder p, p.Chosen, True: If mDone Or Not mLast Is p Then Exit Sub
        End If
        i = BesideOf(mLast, Way)
        If i >= 0 Then ChooseItem mLast, i: Exit Sub
        If Way < 0 And Not mLast.Above Is Nothing Then If Not mLast.Above.IsBar Then ClosePane: Exit Sub
        If Not mTop.IsBar Then
            If (mFlags And BY_KEY) <> 0 Then mDone = True: MenuEndKey = IIf(Way < 0, 37, 39)
            Exit Sub
        End If
    End If
    i = NextOf(mTop, Way)
    If i < 0 Then Exit Sub
    CloseTo mTop
    ChooseItem mTop, i
    If mOpens Then OpenUnder mTop, i, True
End Sub

' The item in the next column that is nearest, -1 for none.
Private Function BesideOf(ByVal P As MenuPane, ByVal Way As Long) As Long
    Dim it As MenuItem, o As MenuItem, i As Long, best As Long
    BesideOf = -1
    Set it = P.Menu.Item(P.Chosen)
    If it Is Nothing Then Exit Function
    For i = 0 To P.Menu.Count - 1
        Set o = P.Menu.Item(i)
        If Sgn(o.X - it.X) = Way Then
            If BesideOf < 0 Then BesideOf = i: best = i
            If o.X = P.Menu.Item(best).X Or Way < 0 Then If o.Y <= it.Y Then BesideOf = i: best = i
        End If
    Next
End Function

' A letter: the item that has it underlined, or starts with it. With several the next one is chosen, a single one is used.
Private Sub LetterKey(ByVal Letter As LongLong)
    Dim m As MenuData, first As Long, n As Long, c As Long, r As LongLong
    If Letter = 13 Or Letter = 27 Then Exit Sub
    mByMouse = False
    Set m = mLast.Menu
    c = AscW(UCase$(ChrW$(Letter And 65535)))
    n = CountLetter(m, mLast.Chosen, c, True, first)
    If first < 0 Then n = CountLetter(m, mLast.Chosen, c, False, first)
    If first >= 0 Then
        If n = 0 Then mDone = True: Exit Sub                          ' (only gray ones)
        ChooseItem mLast, first
        If n = 1 Then UseItem mLast, True
        Exit Sub
    End If
    r = Win32.SendMessageW(mOwner, &H120, (Letter And 65535) Or IIf(mLast.IsBar, 0, &H100000), ObjPtr(m))      ' WM_MENUCHAR
    Select Case r \ 65536
    Case 1: mDone = True                                              ' MNC_CLOSE
    Case 2, 3: ChooseItem mLast, r And 65535: If r \ 65536 = 2 Then UseItem mLast, True      ' MNC_EXECUTE, MNC_SELECT
    Case Else: If mLast.IsBar Then mDone = True Else Win32.MessageBeep 0
    End Select
End Sub

' How many items that are not gray have the letter C: underlined, or with Marked False as the first one of an item without an underlined
' one. First: the next one
' after At, a gray one if there is no other, -1 for none.
Private Function CountLetter(ByVal M As MenuData, ByVal At As Long, ByVal C As Long, ByVal Marked As Boolean, ByRef First As Long) As Long
    Dim i As Long, k As Long, t As String, own As Long
    First = -1
    For k = M.Count To 1 Step -1
        i = (IIf(At < 0, -1, At) + k) Mod M.Count
        t = M.Item(i).Title
        own = AccessLetter(t)
        If Not Marked Then If own = 0 And t <> "" Then own = AscW(UCase$(t)) Else own = 0
        If own = C Then
            If Not M.Item(i).IsGray Then CountLetter = CountLetter + 1: First = i
            If First < 0 Then First = i
        End If
    Next
End Function

' ---------------------------------------------------------------- what the window procedure asks

' A mouse message over the bar, X and Y from its corner: True when it was used.
Public Function MenuBarMouse(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal X As Long, ByVal Y As Long) As Boolean
    Dim r(0 To 3) As Long, m As MenuData, at As Long
    If Msg <> 513 And Msg <> 515 Then Exit Function
    BarPlace hWnd, r
    MenuBarMouse = True
    Set m = MenuAt(GetMenu(hWnd))
    If m Is Nothing Then Exit Function
    at = m.ItemAt(X, Y)
    If at >= 0 Then If m.Item(at).IsButton Then HoldButton hWnd, m, at: Exit Function
    UseBar hWnd, True, r(0) + X, r(1) + Y, 0
End Function

' A button of the bar is held down; let go over it, it sends its command.
Private Sub HoldButton(ByVal hWnd As LongLong, ByVal M As MenuData, ByVal At As Long)
    Dim q(0 To 5) As LongLong, p(0 To 1) As Long, r(0 To 3) As Long, n As Long, k As Long
    If M.Item(At).IsGray Or M.Item(At).Picture > 5 Then Exit Sub      ' (6 and 7: gray)
    Win32.SetCapture hWnd
    M.Pressed = At
    RedrawBar hWnd
    Do Until Win32.GetCapture() <> hWnd
        If Win32.PeekMessageW(VarPtr(q(0)), 0, 0, 0, 1) = 0 Then
            Win32.WaitMessage
        Else
            n = q(1) And &HFFFFFFFF^
            If n = 18 Then k = Win32.PostMessageW(hWnd, 18, q(2), 0): Exit Do      ' WM_QUIT is for the program's own loop
            If n >= 512 And n <= 521 Then
                MousePlace q(0), n, q(3), p
                BarPlace hWnd, r
                k = IIf(M.ItemAt(p(0) - r(0), p(1) - r(1)) = At, At, -1)
                If k <> M.Pressed Then M.Pressed = k: RedrawBar hWnd
                If n = 514 Then Exit Do
            ElseIf n < 256 Or n > 265 Then                            ' (keys do nothing here)
                Win32.DispatchMessageW VarPtr(q(0))
            End If
        End If
    Loop
    If Win32.GetCapture() = hWnd Then Win32.ReleaseCapture
    If M.Pressed = At And n = 514 Then k = Win32.PostMessageW(hWnd, 273, M.Item(At).Id And 65535, 0)      ' WM_COMMAND
    M.Pressed = -1
    RedrawBar hWnd
End Sub

' What a window does with keys and WM_SYSCOMMAND for the bar of the window that it stands in: Alt or F10 alone, Alt with a letter. True when used.
Public Function MenuBarKey(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As Boolean
    Dim h As LongLong
    Select Case Msg
    Case 260                                                          ' WM_SYSKEYDOWN
        If (L And &H40000000) = 0 Then
            mAltKey = 0
            If W = 18 Or W = 121 Then mAltKey = W
        End If
    Case 256: mAltKey = 0
    Case 257, 261                                                     ' WM_KEYUP, WM_SYSKEYUP
        If W <> mAltKey Or W = 0 Then Exit Function
        mAltKey = 0
        Win32.SendMessageW hWnd, 274, &HF100&, 0                      ' SC_KEYMENU
        MenuBarKey = True
    Case 262                                                          ' WM_SYSCHAR
        mAltKey = 0
        Win32.SendMessageW hWnd, 274, &HF100&, W
        MenuBarKey = True
    Case 274
        If (W And &HFFF0) <> &HF100& Then Exit Function
        h = hWnd
        Do Until h = 0
            If GetMenu(h) <> 0 Then UseBar h, False, 0, 0, L: MenuBarKey = True: Exit Function
            h = Win32.GetAncestor(h, 1)                               ' GA_PARENT
        Loop
    End Select
End Function

' The bar is used from the first title, or the last one; IsOpen: with its menu open.
Public Sub MenuBarFrom(ByVal hWnd As LongPtr, ByVal Last As Boolean, ByVal IsOpen As Boolean)
    UseBar hWnd, False, 0, 0, -1 - IIf(Last, 1, 0) - IIf(IsOpen, 2, 0)
End Sub

' Alt is not alone any more: a mouse button was pressed.
Public Sub MenuKeyOff()
    mAltKey = 0
End Sub
