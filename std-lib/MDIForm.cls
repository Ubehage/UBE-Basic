VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MDIForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "ScrollBars"
' VB6's MDIForm (vb6-lang/20-forms.md "MDI"): the window that holds the windows of the project's MDI children. Between its aligned
' controls lies Windows' MDI client, which arranges them; what the user does on that is the MDI form's mouse event.
Option Explicit
Inherits Form
Hides NegotiateMenus
Hides AutoRedraw BorderStyle ClipControls ControlBox CurrentX CurrentY DrawMode DrawStyle DrawWidth FillColor FillStyle Font FontBold FontItalic
Hides FontName FontSize FontStrikethru FontTransparent FontUnderline ForeColor HasDC hDC Image KeyPreview MaxButton MDIChild MinButton Palette PaletteMode
Hides ScaleLeft ScaleMode ScaleTop ScaleX ScaleY Scale ShowInTaskbar WhatsThisButton Circle Cls Line PaintPicture Point [@Print] PrintForm PSet Refresh
Hides TextHeight TextWidth GotFocus LostFocus KeyDown KeyPress KeyUp Paint

Private Const FIRST_CHILD As Long = 57344      ' the numbers of the windows in a menu's list start here

Private mClient As LongLong       ' the MDI client's window
Private mClientProc As LongLong   ' what Windows does with its messages
Private mChild As LongLong        ' the active child, 0 for none
Private mKept As LongLong         ' its own control that had the focus before a child got it: it gets it back when no child is left
Private mAuto As Boolean          ' AutoShowChildren
Private mBars As Boolean          ' ScrollBars
Private mTools As Boolean         ' NegotiateToolbars
Private mNoBar As LongLong        ' an empty menu bar

Friend Sub ResetMore()
    ResetShared vbButtonText, vbApplicationWorkspace
    mClient = 0: mChild = 0: mNoBar = 0: mKept = 0
    mAuto = True: mBars = True: mTools = True
End Sub

Friend Sub CheckModal()
    FormError 403
End Sub

Friend Function Takes(ByVal Box As Control) As Boolean
    Takes = Box.MayStandFree
End Function

Friend Property Get AlignsAll() As Boolean
    AlignsAll = True
End Property

' ---------------------------------------------------------------- the client

' (Its mouse events tell places in the area between its bars; what is dragged tells them in its whole window, as VB6.)
Friend Sub FromScreen(P() As Long)
    Win32.ScreenToClient Handle, VarPtr(P(0))
End Sub

Friend Property Get Ground() As LongLong
    Ground = mClient
End Property

Friend Sub WindowMade()
    Dim c(0 To 1) As LongLong                      ' CLIENTCREATESTRUCT
    c(1) = FIRST_CHILD
    mClient = Win32.CreateWindowExW(IIf(OwnAppearance = 1, 512, 0), StrPtr(Win32.MdiClass()), 0, &H56000001 Or IIf(mBars, &H300000, 0), _
        0, 0, 0, 0, Handle, 0, SysInstance(), VarPtr(c(0)))        ' WS_EX_CLIENTEDGE; WS_CHILD, WS_VISIBLE, WS_CLIP..., MDIS_ALLCHILDSTYLES, WS_HSCROLL, WS_VSCROLL
    If mClient = 0 Then RaiseNumber 7
    MarkWindow mClient, ObjPtr(Me)
    If ProjectCarried Then
        mClientProc = Win32.SetWindowLongPtrW(mClient, -4, AddressOf CountedProc)
    Else
        mClientProc = Win32.SetWindowLongPtrW(mClient, -4, AddressOf WindowProc)
    End If
End Sub

Friend Sub CloseWindow(ByVal Window As LongLong)
    Win32.SetMenu Window, 0
    If mNoBar <> 0 Then Win32.DestroyMenu mNoBar: mNoBar = 0
    Win32.DestroyWindow Window
    mClient = 0
    mChild = 0
End Sub

Friend Property Get DocksFirst() As Boolean
    DocksFirst = True
End Property

' The client gets what the aligned controls leave.
Friend Sub RestArea(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim x As Long, y As Long, w As Long, h As Long
    If mClient = 0 Then Exit Sub
    If Win32.IsIconic(Handle) <> 0 Then Exit Sub
    x = ToPixels(X1): y = ToPixels(Y1): w = ToPixels(X2) - x: h = ToPixels(Y2) - y
    If w < 0 Then w = 0
    If h < 0 Then h = 0
    Win32.SetWindowPos mClient, 0, x, y, w, h, 20
End Sub

Friend Function PartProc(ByVal hWnd As LongLong) As LongLong
    If hWnd = mClient Then PartProc = mClientProc
End Function

Friend Function PartMessage(ByVal hWnd As LongLong, ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    If Handle = 0 Then Exit Function
    Select Case Msg
    Case 20                                        ' WM_ERASEBKGND
        Surface.Backdrop W
        Result = 1
        PartMessage = True
    Case 32, 123, 512 To 526, 533, 673, 675
        PartMessage = BoardMessage(Msg, W, L, Result)
    End Select
End Function

Friend Sub GroundChanged()
    If mClient <> 0 Then Win32.InvalidateRect mClient, 0, 1
End Sub

Friend Sub LooksChanged()
    GroundChanged
End Sub

Friend Function Rest(ByVal hWnd As LongLong, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Rest = Win32.DefFrameProcW(hWnd, mClient, Msg, W, L)
End Function

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim b As MenuBar, c As Control
    If Handle = 0 Then Exit Function
    Select Case Msg
    Case 5                                         ' WM_SIZE (Windows' own procedure would give the client the whole window)
        OnMessage = FormMessage(Msg, W, L, Result)
        OnMessage = True
    Case 7                                         ' WM_SETFOCUS: back to its own control, or to the active child
        Set c = ControlAt(FocusedAt)
        If Not c Is Nothing Then If Not c.CanFocus() Then Set c = Nothing
        If c Is Nothing And mChild <> 0 Then
            Win32.SetFocus FormObject(mChild).Handle
            OnMessage = True
        ElseIf c Is Nothing And CanTake(StillOn(mKept)) Then
            GiveFocus StillOn(mKept).Handle
            OnMessage = True
        Else
            OnMessage = FormMessage(Msg, W, L, Result)
        End If
    Case 273                                       ' WM_COMMAND: above FIRST_CHILD the children in a menu's list, and the buttons of a maximized one
        If L <> 0 Then
            OnMessage = FormMessage(Msg, W, L, Result)
        ElseIf W > 0 And W < FIRST_CHILD Then
            Set b = BarNow()
            If Not b Is Nothing Then b.Chosen CLng(W)
            OnMessage = True
        End If
    Case 279                                       ' WM_INITMENUPOPUP (Windows fills the list of the children after this)
        If PopupForm <> 0 Then
            OnMessage = FormMessage(Msg, W, L, Result)
        ElseIf (L And &H10000) = 0 Then
            Set b = BarNow()
            If Not b Is Nothing Then b.Opening W
            If mClient <> 0 Then Win32.SendMessageW mClient, 564, 0, 0        ' WM_MDIREFRESHMENU
        End If
    Case Else
        OnMessage = FormMessage(Msg, W, L, Result)
    End Select
End Function

Private Function CanTake(ByVal Box As Control) As Boolean
    If Not Box Is Nothing Then CanTake = Box.CanFocus()
End Function

Friend Function FrameKey(ByVal Place As LongLong) As Boolean
    FrameKey = (Win32.TranslateMDISysAccel(mClient, Place) <> 0)
End Function

' ---------------------------------------------------------------- the children

Friend Property Set ActiveChild(ByVal Child As Form)
    mChild = ObjPtr(Child)
    ShowBars
End Property

' The active child fills the client.
Friend Property Get IsFilled() As Boolean
    If mChild <> 0 Then IsFilled = (Win32.IsZoomed(FormObject(mChild).Handle) <> 0)
End Property

Friend Sub Activate(ByVal Child As Form)
    Dim h As LongLong
    h = Child.Handle
    Win32.SendMessageW mClient, 546, h, 0          ' WM_MDIACTIVATE
    If Child.Handle = 0 Then Exit Sub
    ' (Windows says nothing when it was the active one while it was hidden)
    If mChild <> ObjPtr(Child) Then Set ActiveChild = Child
    If Win32.GetActiveWindow() <> Handle Then Exit Sub
    If Win32.IsChild(h, Win32.GetFocus()) = 0 And Win32.GetFocus() <> h Then Win32.SetFocus h
End Sub

' Another child is to be the active one, and Child goes behind all.
Friend Sub Leave(ByVal Child As Form)
    If mChild = ObjPtr(Child) Then Win32.SendMessageW mClient, 548, Child.Handle, 0        ' WM_MDINEXT
End Sub

' Child is hidden or gone.
Friend Sub Left1(ByVal Child As Form)
    If mChild <> ObjPtr(Child) Then ShowBars: Exit Sub
    mChild = 0
    ShowBars
    If Handle = 0 Then Exit Sub
    If Win32.GetActiveWindow() = Handle Then Win32.SetFocus Handle
End Sub

' The focus is on Child: its own controls no longer have it, and Child is the active one.
Friend Sub ChildHasFocus(ByVal Child As Form)
    If FocusedAt <> 0 Then mKept = FocusedAt
    ForgetControl
    If mChild <> ObjPtr(Child) Then Win32.SendMessageW mClient, 546, Child.Handle, 0
End Sub

' ---------------------------------------------------------------- the menu bar

Friend Property Get HasOwnBar() As Boolean
End Property

' The menus of the active child, else its own.
Private Function BarNow() As MenuBar
    If mChild <> 0 Then Set BarNow = FormObject(mChild).Menus
    If BarNow Is Nothing Then Set BarNow = Menus
End Function

Friend Sub PutBar(ByVal Bar As LongLong)
    ShowBars
End Sub

Friend Sub ShowBars()
    Dim b As MenuBar
    If Handle = 0 Or mClient = 0 Then Exit Sub
    Set b = BarNow()
    If Not b Is Nothing Then
        If b.IsSeen Then
            Win32.SendMessageW mClient, 560, b.Top.Handle, b.ListHandle      ' WM_MDISETMENU
            Win32.DrawMenuBar Handle
            Exit Sub
        End If
    End If
    ' (a maximized child has its buttons there also without menus)
    If IsFilled And mNoBar <> 0 Then
        If Win32.GetMenuItemCount(mNoBar) > 0 Then
            ' Windows has put them on the empty bar already, also while it was not shown; TakeOff would give it a second set
            If Win32.GetMenu(Handle) <> mNoBar Then Win32.SetMenu Handle, mNoBar
            Win32.DrawMenuBar Handle
            Exit Sub
        End If
    End If
    If Win32.GetMenu(Handle) <> 0 Or IsFilled Then TakeOff
    If IsFilled Then Win32.DrawMenuBar Handle Else If Win32.GetMenu(Handle) <> 0 Then Win32.SetMenu Handle, 0
End Sub

' A child was maximized or restored.
Friend Sub ChildSized()
    If Handle = 0 Or mClient = 0 Then Exit Sub
    If mNoBar = 0 And Not IsFilled Then Exit Sub
    If Win32.GetMenu(Handle) = 0 Or Win32.GetMenu(Handle) = mNoBar Then If (Win32.GetMenu(Handle) <> 0) <> IsFilled Then ShowBars
End Sub

' The bar that is shown gets back what it was (Windows puts the buttons of a maximized child on it), and an empty one takes its place.
Private Sub TakeOff()
    If mNoBar = 0 Then mNoBar = Win32.CreateMenu()
    Win32.SendMessageW mClient, 560, mNoBar, 0
End Sub

Friend Sub FreeBar()
    If Handle = 0 Or mClient = 0 Then Exit Sub
    If Win32.GetMenu(Handle) <> 0 And IsFilled Then TakeOff
End Sub

Friend Function BarShown() As MenuBar
    Set BarShown = BarNow()
End Function

Friend Property Get HasMenus() As Boolean
    HasMenus = Not BarNow() Is Nothing
End Property

Friend Function Shortcut(ByVal Keys As Long) As Boolean
    Dim b As MenuBar
    Set b = BarNow()
    Shortcut = b.Shortcut(Keys)
End Function

' ---------------------------------------------------------------- the members

' The active child, or Nothing.
Public Property Get ActiveForm() As Form
    Ready
    Set ActiveForm = FormObject(mChild)
End Property

' The control with the focus: its own, else that of the active child.
Public Property Get ActiveControl() As Control
    Ready
    If FocusedAt <> 0 Then
        Set ActiveControl = ControlAt(FocusedAt)
    ElseIf mChild <> 0 Then
        Set ActiveControl = FormObject(mChild).ActiveControl
    End If
End Property

' A child is shown when it is loaded.
Public Property Get AutoShowChildren() As Boolean
    Ready
    AutoShowChildren = mAuto
End Property

Public Property Let AutoShowChildren(ByVal NewValue As Boolean)
    Ready
    mAuto = NewValue
End Property

Public Property Get ScrollBars() As Boolean
    Ready
    ScrollBars = mBars
End Property

Friend Property Let ScrollBars(ByVal NewValue As Boolean)
    mBars = NewValue
End Property

Public Property Get NegotiateToolbars() As Boolean
    Ready
    NegotiateToolbars = mTools
End Property

Friend Property Let NegotiateToolbars(ByVal NewValue As Boolean)
    mTools = NewValue
End Property

' What the children have: the area between the aligned controls, in twips.
Private Function AreaNow(ByVal Which As Long) As Single
    Dim r(0 To 3) As Long
    If Win32.IsIconic(Handle) <> 0 Then Exit Function
    Win32.GetClientRect mClient, VarPtr(r(0))
    AreaNow = ToTwips(r(Which))
End Function

Public Property Get ScaleWidth() As Single
    Ready
    ScaleWidth = AreaNow(2)
End Property

Public Property Let ScaleWidth(ByVal NewWidth As Single)
    FormError 383, "ScaleWidth"
End Property

Public Property Get ScaleHeight() As Single
    Ready
    ScaleHeight = AreaNow(3)
End Property

Public Property Let ScaleHeight(ByVal NewHeight As Single)
    FormError 383, "ScaleHeight"
End Property

' vbCascade, vbTileHorizontal, vbTileVertical, vbArrangeIcons.
Public Sub Arrange(ByVal Arrangement As Integer)
    Ready
    Select Case Arrangement
    Case vbCascade: Win32.SendMessageW mClient, 551, 0, 0            ' WM_MDICASCADE
    Case vbTileHorizontal: Win32.SendMessageW mClient, 550, 1, 0     ' WM_MDITILE
    Case vbTileVertical: Win32.SendMessageW mClient, 550, 0, 0
    Case vbArrangeIcons: Win32.SendMessageW mClient, 552, 0, 0       ' WM_MDIICONARRANGE
    Case Else: RaiseNumber 5
    End Select
End Sub
