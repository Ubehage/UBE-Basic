VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MenuData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A menu as MenuBars.bas keeps it: its items, their places and their look. Its address is its handle.
Option Explicit

Private Const SIGN_WIDE As Long = 18  ' the room for the signs of a window's own menu
Private Const ICON_WIDE As Long = 21  ' and for the icon of a maximized MDI child in the bar

Public NextOne As MenuData        ' the list of all menus (MenuBars.bas)
Public IsSystem As Boolean        ' a window's own menu
Public Selected As Long           ' of a bar: the title that is chosen now, -1 for none
Public Pressed As Long            ' of a bar: the button that is held down, -1 for none
Private mItems() As MenuItem
Private mCount As Long
Private mWide As Long             ' the size of all its items
Private mHigh As Long

Private Sub Class_Initialize()
    Selected = -1: Pressed = -1
    ReDim mItems(0 To 7)
End Sub

' The place of an item, -1 when it is not here (any more).
Public Function PlaceOf(ByVal It As MenuItem) As Long
    Dim i As Long
    PlaceOf = -1
    For i = 0 To mCount - 1
        If mItems(i) Is It Then PlaceOf = i: Exit Function
    Next
End Function

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Get Item(ByVal At As Long) As MenuItem
    If At >= 0 And At < mCount Then Set Item = mItems(At)
End Property

' Its texts go from right to left; in a menu that opens the first column stands at the right and all else is mirrored too (MFT_RIGHTORDER).
Public Property Get FromRight() As Boolean
    Dim i As Long
    For i = 0 To mCount - 1
        If (mItems(i).Kind And &H2000) <> 0 Then FromRight = True: Exit For
    Next
End Property

Public Property Get Wide() As Long
    Wide = mWide
End Property

Public Property Get High() As Long
    High = mHigh
End Property

Public Sub Insert(ByVal At As Long, ByVal NewOne As MenuItem)
    Dim i As Long
    If At < 0 Or At > mCount Then At = mCount
    If mCount > UBound(mItems) Then ReDim Preserve mItems(0 To mCount * 2)
    For i = mCount To At + 1 Step -1
        Set mItems(i) = mItems(i - 1)
    Next
    Set mItems(At) = NewOne
    mCount = mCount + 1
End Sub

Public Sub Remove(ByVal At As Long)
    Dim i As Long
    mCount = mCount - 1
    For i = At To mCount - 1
        Set mItems(i) = mItems(i + 1)
    Next
    Set mItems(mCount) = Nothing
End Sub

' ---------------------------------------------------------------- places

' The items of a popup window under each other, in columns when an item starts a new one, from 0, 0 on.
Public Sub LayOut()
    Dim dc As LongLong, i As Long, first As Long, x As Long
    dc = Win32.GetDC(0)
    mWide = 0: mHigh = 0
    Do While first < mCount
        i = first + 1
        Do While i < mCount
            If (mItems(i).Kind And &H60) <> 0 Then Exit Do            ' MFT_MENUBARBREAK, MFT_MENUBREAK
            i = i + 1
        Loop
        If first > 0 Then x = mWide + MenuEdge() + 1
        LayColumn dc, first, i - 1, x
        first = i
    Loop
    If FromRight Then TurnRound
    Win32.ReleaseDC 0, dc
End Sub

' All places are counted from the other side.
Private Sub TurnRound()
    Dim i As Long
    For i = 0 To mCount - 1
        mItems(i).X = mWide - mItems(i).X - mItems(i).Wide
    Next
End Sub

Private Sub LayColumn(ByVal Dc As LongLong, ByVal First As Long, ByVal Last As Long, ByVal X As Long)
    Dim i As Long, y As Long, w As Long, left1 As Long, right1 As Long, it As MenuItem, plain1 As New MenuItem, unit As Long
    Dim lines As Long, signs As Long
    unit = MenuUnit()
    For i = First To Last
        If mItems(i).HasSign Then signs = SIGN_WIDE + 3
    Next
    For i = First To Last
        Set it = mItems(i)
        w = MenuTextWide(Dc, it, it.Title)
        If w > left1 Then left1 = w
        w = MenuTextWide(Dc, plain1, it.Keys)                          ' (not bold, though they are drawn so)
        If w > right1 Then right1 = w
        it.High = MenuLineHigh()
        If it.IsLine Then it.High = it.High \ 2: lines = lines + 1
        If it.HasSign Then it.High = it.High + 2
        it.TextAt = Win32.GetSystemMetrics(71) + MenuEdge() + 1 + IIf(signs > 0, SIGN_WIDE + 1, 0)
        it.X = X: it.Y = y
        y = y + it.High
    Next
    w = left1 + 2 * Win32.GetSystemMetrics(71) + 2 * unit + 1 + signs ' SM_CXMENUCHECK
    If right1 > 0 Then w = w + unit + 1 + right1
    If lines > Last - First Then w = Win32.GetSystemMetrics(71) + unit + 1
    For i = First To Last
        mItems(i).Wide = w
        mItems(i).KeysAt = left1 + unit + 3 + IIf(signs > 0, 2, 0)
    Next
    mWide = X + w
    If y > mHigh Then mHigh = y
End Sub

' The titles of a bar in a window Wide pixels wide, in as many rows as they need. (A row ends with a bit of space.)
Public Sub LayBar(ByVal Wide As Long)
    Dim dc As LongLong, i As Long, x As Long, y As Long, it As MenuItem
    dc = Win32.GetDC(0)
    For i = 0 To mCount - 1
        Set it = mItems(i)
        it.High = MenuLineHigh()
        it.Wide = MenuTextWide(dc, it, it.Text) + 2 * MenuUnit() + 2
        If it.Picture = 1 Then it.Wide = ICON_WIDE                    ' HBMMENU_SYSTEM
        If it.IsButton Then it.Wide = it.High
        If x > 0 And (x + it.Wide + IIf(it.Picture <> 0, 0, MenuUnit() + 1) > Wide Or (it.Kind And &H60) <> 0) Then x = 0: y = y + it.High
        it.X = x: it.Y = y
        x = x + it.Wide
    Next
    MoveRight Wide - x, y
    mWide = Wide: mHigh = y + Win32.GetSystemMetrics(15)              ' SM_CYMENU
    Win32.ReleaseDC 0, dc
End Sub

' From the first item with MFT_RIGHTJUSTIFY on they stand at the right end of the bar; only in its last row.
Private Sub MoveRight(ByVal By As Long, ByVal Row As Long)
    Dim i As Long, found As Boolean
    For i = 0 To mCount - 1
        If (mItems(i).Kind And &H4000) <> 0 Then found = True
        If found And mItems(i).Y = Row Then mItems(i).X = mItems(i).X + By
    Next
End Sub

' The item at a place, -1 for none.
Public Function ItemAt(ByVal X As Long, ByVal Y As Long) As Long
    Dim i As Long, it As MenuItem
    For i = 0 To mCount - 1
        Set it = mItems(i)
        If X >= it.X And X < it.X + it.Wide And Y >= it.Y And Y < it.Y + it.High Then ItemAt = i: Exit Function
    Next
    ItemAt = -1
End Function

' ---------------------------------------------------------------- the look

' Everything in a popup window, whose items start at X, Y.
Public Sub Paint(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Chosen As Long, ByVal WithKeys As Boolean)
    Dim i As Long, it As MenuItem, at As Long
    For i = 0 To mCount - 1
        Set it = mItems(i)
        If (it.Kind And &H20) <> 0 And i > 0 Then
            at = X + it.X - MenuEdge()
            If FromRight Then at = X + it.X + it.Wide + MenuEdge() - 2
            MenuFill Dc, at, Y, 1, mHigh, 16                          ' COLOR_3DSHADOW, COLOR_3DHILIGHT
            MenuFill Dc, at + 1, Y, 1, mHigh, 20
        End If
        PaintItem Dc, it, X + it.X, Y + it.Y, i = Chosen, WithKeys
    Next
End Sub

Private Sub PaintItem(ByVal Dc As LongLong, ByVal It As MenuItem, ByVal X As Long, ByVal Y As Long, _
        ByVal IsChosen As Boolean, ByVal WithKeys As Boolean)
    Dim ink As Long
    If It.IsLine Then
        MenuFill Dc, X + 1, Y + (It.High - 2) \ 2, It.Wide - 2, 1, 16
        MenuFill Dc, X + 1, Y + It.High \ 2, It.Wide - 2, 1, 20
        Exit Sub
    End If
    ink = 7                                                           ' COLOR_MENUTEXT
    If IsChosen Then MenuBox Dc, X, Y, It.Wide, It.High: ink = 14      ' COLOR_HIGHLIGHTTEXT
    If It.IsGray Then
        ink = 17                                                      ' COLOR_GRAYTEXT
        If Not IsChosen Then WriteItem Dc, It, X + 1, Y + 1, 20, True, WithKeys: ink = 16      ' (a light edge behind it)
    End If
    WriteItem Dc, It, X, Y, ink, ink = 16, WithKeys
End Sub

Private Sub WriteItem(ByVal Dc As LongLong, ByVal It As MenuItem, ByVal X As Long, ByVal Y As Long, ByVal Ink As Long, _
        ByVal Hard As Boolean, ByVal WithKeys As Boolean)
    Dim w As Long, at As Long, keysAt As Long, isBold As Boolean
    w = Win32.GetSystemMetrics(71)
    isBold = (It.State And &H1000) <> 0
    If (It.State And 8) <> 0 Then
        MenuMark Dc, IIf((It.Kind And &H200) <> 0, 2, 1), X + IIf(FromRight, It.Wide - w, 0), Y, w, It.High, Ink      ' MFT_RADIOCHECK
    End If
    If It.HasSign Then MenuMark Dc, It.Picture, X + w + 1, Y, SIGN_WIDE, It.High, Ink
    at = X + It.TextAt: keysAt = at + It.KeysAt
    If FromRight Then at = X + It.Wide - It.TextAt: keysAt = at - It.KeysAt
    MenuWrite Dc, It.Title, at, Y, It.High, Ink, Hard, WithKeys, isBold, FromRight
    MenuWrite Dc, It.Keys, keysAt, Y, It.High, Ink, Hard, WithKeys, isBold, FromRight
    If It.Under <> 0 Then MenuMark Dc, IIf(FromRight, 15, 3), X + IIf(FromRight, 0, It.Wide - w), Y, w, It.High, Ink
End Sub

' The icon and the buttons of a maximized MDI child. (The button to minimize touches the next one.)
Private Sub PaintPicture(ByVal Dc As LongLong, ByVal It As MenuItem, ByVal IsDown As Boolean)
    Dim x As Long, y As Long, icon As LongLong, r As Long, k As Long, gray As Boolean
    x = It.X: y = It.Y + 2
    If It.Picture = 1 Then
        icon = Captions.IconOf(It.Data)
        If icon <> 0 Then r = Win32.DrawIconEx(Dc, x + 4, y, icon, 16, 16, 0, 0, 3)
        Exit Sub
    End If
    gray = It.Picture >= 6                                            ' HBMMENU_MBAR_CLOSE_D, MINIMIZE_D
    If It.Picture = 3 Or It.Picture = 7 Then x = x + 2
    If IsDown Then k = 1
    MenuFill Dc, x, y, 17, 15, IIf(IsDown, 20, 21)                    ' COLOR_3DHILIGHT, 3DDKSHADOW
    MenuFill Dc, x, y, 16, 14, IIf(IsDown, 21, 20)
    MenuFill Dc, x + 1, y + 1, 15, 13, IIf(IsDown, 22, 16)            ' COLOR_3DLIGHT, 3DSHADOW
    MenuFill Dc, x + 1, y + 1, 14, 12, IIf(IsDown, 16, 22)
    MenuFill Dc, x + 2, y + 2, 13, 11, 15                             ' COLOR_3DFACE
    If gray Then MenuMark Dc, ButtonSign(It.Picture), x + 1, y + 1, 17, 15, 20
    MenuMark Dc, ButtonSign(It.Picture), x + k, y + k, 17, 15, IIf(gray, 16, 18)      ' COLOR_BTNTEXT
End Sub

' The sign of a button for MenuMark.
Private Function ButtonSign(ByVal Picture As Long) As Long
    Select Case Picture
    Case 5, 6: ButtonSign = 12
    Case 2: ButtonSign = 13
    Case Else: ButtonSign = 14
    End Select
End Function

' The bar in a window; Faded: the window is not the active one; WithKeys: its letters are underlined.
Public Sub PaintBar(ByVal Dc As LongLong, ByVal Wide As Long, ByVal High As Long, ByVal Faded As Boolean, ByVal WithKeys As Boolean)
    Dim i As Long, it As MenuItem, ink As Long, gray As Boolean
    MenuFill Dc, 0, 0, Wide, High, 30                                 ' COLOR_MENUBAR
    For i = 0 To mCount - 1
        Set it = mItems(i)
        ink = 7: gray = Faded Or it.IsGray
        If i = Selected Then
            MenuBox Dc, it.X, it.Y, it.Wide, it.High
            If gray Then ink = 17 Else ink = 14
        ElseIf gray Then
            ink = 16
        End If
        If it.Picture <> 0 Then PaintPicture Dc, it, i = Pressed
        MenuWrite Dc, it.Text, it.X + IIf(FromRight, it.Wide - MenuUnit() - 1, MenuUnit() + 1), it.Y, it.High, ink, ink = 16, WithKeys, _
            (it.State And &H1000) <> 0, FromRight
    Next
End Sub
