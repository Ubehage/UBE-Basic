VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ChildForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Carried members", "FrameReady"
' A form whose .frm says MDIChild: its window stands in the MDI form of the project (vb6-lang/20-forms.md "MDI"). For a program it is a Form.
Option Explicit
Inherits Form

Private mFrame As LongLong        ' the address of the MDI form, which is loaded as long as this one

' The project's MDI form: the compiler writes that.
Friend Function [@mdi]() As Form
End Function

Private Function FrameOf() As MDIForm
    Set FrameOf = FormObject(mFrame)
End Function

' (FormData.FormDoor: whose thread it will be on)
Friend Function FrameReady() As LongLong
    Dim f As Form
    Set f = [@mdi]
    If f Is Nothing Then Exit Function
    f.Ready
    FrameReady = ObjPtr(f)
End Function

Friend Sub BeforeLoad()
    Dim f As Form
    Set f = [@mdi]
    If f Is Nothing Then FormError 366
    f.Ready
    mFrame = ObjPtr(f)
End Sub

Friend Property Get ShowsItself() As Boolean
    ShowsItself = FrameOf.AutoShowChildren
End Property

Friend Property Get OwnerAt() As LongLong
    OwnerAt = mFrame
End Property

Friend Property Get AskMode() As Integer
    AskMode = vbFormMDIForm
End Property

Friend Function TopForm() As Form
    Set TopForm = FormObject(mFrame)
End Function

Friend Sub CheckModal()
    FormError 404
End Sub

Public Property Get MDIChild() As Boolean
    Ready
    MDIChild = True
End Property

' ---------------------------------------------------------------- the window

Friend Function Styles() As Long
    Styles = FormStyles() Or &H40000000                           ' WS_CHILD
    If BorderStyle = 0 Then Styles = Styles And Not &H30000
End Function

Friend Function ExStyles() As Long
    ExStyles = FormExStyles() Or 64                               ' WS_EX_MDICHILD
End Function

Friend Function ParentNow() As LongLong
    ParentNow = FrameOf.Ground
End Function

' Windows places it, a little further down and to the right each time; one that can be sized gets its size too.
Friend Sub FirstPlace(ByRef X As Long, ByRef W As Long, ByRef H As Long)
    X = &H80000000                                                ' CW_USEDEFAULT
    If BorderStyle = 2 Or BorderStyle = 5 Then W = X: H = X
End Sub

Friend Sub PutInMiddle()
End Sub

Friend Sub Origin(P() As Long)
    Win32.ClientToScreen ParentNow(), VarPtr(P(0))
End Sub

Friend Function Rest(ByVal hWnd As LongLong, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Rest = Win32.DefMDIChildProcW(hWnd, Msg, W, L)
End Function

' The MDI form comes with it; the child that is shown is the active one, and maximized when the active one was.
Friend Sub ShowWindowAs(ByVal How As Long)
    Dim f As MDIForm
    Set f = FrameOf
    f.ShowNow
    If Handle = 0 Then Exit Sub                                   ' (its Resize unloaded this)
    If (How = 5 Or How = 9) And MaxButton Then If f.IsFilled Then How = 3
    Win32.ShowWindow Handle, How
    f.Activate Me
End Sub

Friend Sub HideWindow()
    Dim f As MDIForm
    Set f = FrameOf
    f.Leave Me
    If Win32.IsZoomed(Handle) <> 0 Then Win32.ShowWindow Handle, 9     ' (else its buttons stay in the menu bar)
    Win32.ShowWindow Handle, 0
    f.Left1 Me
    Unsee
End Sub

Friend Sub CloseWindow(ByVal Window As LongLong)
    Dim f As MDIForm
    Set f = FrameOf
    Win32.SendMessageW f.Ground, 545, Window, 0                   ' WM_MDIDESTROY
    f.Left1 Me
End Sub

Friend Sub ComeForward()
    FrameOf.ShowNow
    SetFocus
End Sub

' (A modal form disables the MDI form's window, and that is enough.)
Friend Sub EnabledChanged()
    If Handle <> 0 Then Win32.EnableWindow Handle, -CLng(IsOn)
End Sub

Friend Sub FocusHere()
    FrameOf.ChildHasFocus Me
End Sub

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim h As LongLong
    h = Handle
    If h = 0 Then Exit Function
    Select Case Msg
    Case 546                                                      ' WM_MDIACTIVATE
        If L = h Then Set FrameOf.ActiveChild = Me
    Case 5                                                        ' WM_SIZE: first the others, whose size may follow from this
        Result = Win32.DefMDIChildProcW(h, Msg, W, L)
        FrameOf.ChildSized
        If Handle = h Then OnMessage = FormMessage(Msg, W, L, Result)
        OnMessage = True
    Case 15                                                       ' WM_PAINT: of a minimized one Windows alone paints the title
        If Win32.IsIconic(h) = 0 Then OnMessage = FormMessage(Msg, W, L, Result)
    Case Else
        OnMessage = FormMessage(Msg, W, L, Result)
    End Select
End Function

' ---------------------------------------------------------------- its menus are in the MDI form's window

Friend Property Get HasOwnBar() As Boolean
End Property

Friend Sub PutBar(ByVal Bar As LongLong)
    FrameOf.ShowBars
End Sub

Friend Sub FreeBar()
    FrameOf.FreeBar
End Sub

Friend Property Get HasMenus() As Boolean
    HasMenus = FrameOf.HasMenus
End Property

Friend Function Shortcut(ByVal Keys As Long) As Boolean
    Shortcut = FrameOf.Shortcut(Keys)
End Function

Friend Function FrameKey(ByVal Place As LongLong) As Boolean
    FrameKey = FrameOf.FrameKey(Place)
End Function

' ---------------------------------------------------------------- the members

Public Sub SetFocus()
    Ready
    If Not Visible Or Not IsOn Then RaiseNumber 5
    FrameOf.Activate Me
    Win32.SetFocus Handle
End Sub

' The one in front is the active one.
Public Sub ZOrder(Optional Position As Variant)
    Dim p As Long
    Ready
    If Not IsMissing(Position) Then p = Position
    If p < 0 Or p > 1 Then RaiseNumber 5
    If p = 0 And Visible Then
        FrameOf.Activate Me
    Else
        FrameOf.Leave Me
        Win32.SetWindowPos Handle, p, 0, 0, 0, 0, 19
    End If
End Sub
