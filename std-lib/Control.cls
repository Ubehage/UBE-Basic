VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Control"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "Index"
' What the controls share (vb6-lang/20-forms.md "Common members of forms and controls", 21-controls-a.md "Shared control machinery").
Option Explicit
Inherits Visual
Hides ScaleMode ScaleLeft ScaleTop ScaleWidth ScaleHeight ScaleX ScaleY Scale CurrentX CurrentY DrawMode DrawStyle DrawWidth FillStyle FillColor
Hides FontTransparent AutoRedraw HasDC hDC Line Circle PSet Point Cls [@Print] TextWidth TextHeight Picture Image PaintPicture
Hides DataSource DataField DataMember DataChanged DataFormat
Hides LinkTopic LinkItem LinkMode LinkTimeout LinkExecute LinkPoke LinkRequest LinkSend

Public Event Validate(Cancel As Boolean)

Private mForm As LongLong         ' the form's address; 0 when that is gone
Private mBox As LongLong          ' what it stands on: the form's address, or that of a container on it
Private mRaw As Boolean           ' its form is setting its first properties: places are twips then, whatever the units
Private mX As Long                ' its place there and its size, in twips
Private mY As Long
Private mW As Long
Private mH As Long
Private mShown As Boolean         ' Visible
Private mTab As Long
Private mStop As Boolean
Private mValidates As Boolean
Private mHelpTopic As Long        ' WhatsThisHelpID
Private mHeld As Long             ' the mouse buttons that went down on it
Private mLayer As Long            ' of a control without a window: ZOrder
Private mElement As Long          ' its Index in a control array and 1; 0 when it is in none
Private mByCode As Boolean        ' made by Load or Controls.Add
Private mGone As Boolean          ' and unloaded again
Private mTip As String            ' ToolTipText
Private mOver As Boolean          ' the mouse is on it
Private mDrag As Integer          ' DragMode
Private mDragIcon As StdPicture
Private mOleDrags As Boolean      ' OLEDragMode

' ---------------------------------------------------------------- for std-lib

' Made or made again by its form: everything as in a new one.
Friend Sub Attach(ByVal Box As Visual, ByVal ControlName As String)
    mForm = ObjPtr(Box.FormOf())
    mBox = ObjPtr(Box)
    mRaw = True
    OwnName = ControlName
    mX = 0: mY = 0: mW = 0: mH = 0
    mShown = True: mStop = True: mValidates = True: mLayer = 0: mHelpTopic = 0: mHeld = 0: mGone = False: mTip = "": mOver = False: mDrag = 0
    Set mDragIcon = Nothing
    mOleDrags = False
    Reset
    FormObject(mForm).AddControl Me
    If TakesTab Then mTab = FormObject(mForm).TabCount - 1
End Sub

' It stands on Box of another form now, as it is.
Friend Sub ComeTo(ByVal Box As Visual)
    mForm = ObjPtr(Box.FormOf())
    mBox = ObjPtr(Box)
    FormObject(mForm).AddControl Me
    mTab = FormObject(mForm).TabCount - 1
End Sub

' It may stand on an MDI form itself: it keeps to an edge, or is not seen.
Friend Property Get MayStandFree() As Boolean
End Property

' ---- what only a UserControl does (VBControlExtender)

' The form is shown for the first time; its window is about to go.
Friend Sub Appear()
End Sub

Friend Sub Closing()
End Sub

' The focus comes into it from outside, goes out of it (events), and another control has it.
Friend Sub RaiseEnter()
End Sub

Friend Sub RaiseExit()
End Sub

Friend Sub Leaves()
End Sub

' It gets the focus, from Tab with Shift: Back.
Friend Sub Enter(ByVal Back As Boolean)
    GiveFocus Handle
End Sub

Friend Sub Gather(List() As LongLong, ByRef Count As Long)
End Sub

Friend Function DeepFocus() As LongLong
    DeepFocus = ObjPtr(Me)
End Function

' The form has another BackColor, ForeColor, Font ..., as the ambient property Name says.
Friend Sub AmbientChanged(ByVal Name As String)
End Sub

' ---- its text underlines Letter (a capital)
Friend Function HasLetter(ByVal Letter As Long) As Boolean
    HasLetter = AccessLetter(AccessText()) = Letter
End Function

' It has a TabIndex.
Friend Property Get TakesTab() As Boolean
    TakesTab = True
End Property

' Its properties become those of Other, the first element of its array, but it is not visible.
Friend Sub CopyFrom(ByVal Other As Control)
    CopyControl Other
End Sub

' What all controls have of that.
Friend Sub CopyControl(ByVal Other As Control)
    CopyShared Other
    mX = Other.TwipsLeft: mY = Other.TwipsTop: mW = Other.TwipsWidth: mH = Other.TwipsHeight
    mStop = Other.TabStop: mValidates = Other.Validates: mHelpTopic = Other.WhatsThisHelpID: mTip = Other.TipText
    mShown = False
    mDrag = Other.DragMode
    Set mDragIcon = Other.DragPicture
    mOleDrags = (Other.OLEDragMode = 1)
End Sub

' What Controls.Add gives it.
Friend Sub StartSize()
    StartAs 1200, 480
End Sub

Friend Sub StartAs(ByVal W As Long, ByVal H As Long)
    mShown = False
    PutSize 0, 0, W, H
End Sub

Friend Property Get TipText() As String
    TipText = mTip
End Property

' DragMode is 1.
Friend Property Get DragsSelf() As Boolean
    DragsSelf = (mDrag = 1)
End Property

Friend Property Get DragPicture() As StdPicture
    Set DragPicture = mDragIcon
End Property

Friend Sub PressGone()
    mHeld = 0
End Sub

' Its rectangle on the screen, in pixels.
Friend Sub ScreenPlace(R() As Long)
    If Handle <> 0 Then
        Win32.GetWindowRect Handle, VarPtr(R(0))
    Else
        R(0) = ToPixels(mX): R(1) = ToPixels(mY)
        Win32.ClientToScreen VisualAt(mBox).Ground, VarPtr(R(0))
        R(2) = R(0) + ToPixels(mW): R(3) = R(1) + ToPixels(mH)
    End If
End Sub

Friend Sub FromScreen(P() As Long)
    If Handle <> 0 Then
        Win32.ScreenToClient Handle, VarPtr(P(0))
    Else
        Win32.ScreenToClient VisualAt(mBox).Ground, VarPtr(P(0))
        P(0) = P(0) - ToPixels(mX): P(1) = P(1) - ToPixels(mY)
    End If
End Sub

' For OleDrag: what it can be the source or target of without events. 0 nothing, 1 the text of an edit control, 2 the items of a list, 3 the
' text part of a ComboBox, 4 a picture. That part, those items (at a place in the list) and that picture.
Friend Property Get OleKind() As Long
End Property

Friend Property Get OlePart() As LongLong
End Property

Friend Sub OleItems(ByVal L As LongLong, ByRef Held As Variant)
End Sub

Friend Property Get OlePicture() As StdPicture
End Property

Friend Property Get LinkPicture() As StdPicture
End Property

Friend Property Set OlePicture(ByVal NewPicture As StdPicture)
End Property

' Its text was dragged away.
Friend Sub OleTaken()
End Sub

' An OLE container (OleKind 5) is offered the data Source of another program (an IDataObject). What is done with it.
Friend Function OleDropped(ByVal Source As LongLong, ByVal Keys As Long, ByVal May As Long, ByVal Drops As Boolean) As Long
End Function

Friend Property Get DropsAlone() As Boolean
    DropsAlone = (OleKind = 1 Or OleKind >= 4)
End Property

' A mouse button is held that went down on it.
Friend Property Get IsHeld() As Boolean
    IsHeld = mHeld <> 0
End Property

' Of the same group as Other (OptionButton): the arrow keys go from one to the other.
Friend Function SameGroup(ByVal Other As Control) As Boolean
End Function

' Its time is up (a Timer).
Friend Sub Tick()
End Sub

' The user moved it (a scroll bar).
Friend Sub Scrolled(ByVal Code As Long)
End Sub

' It, or a part of it, has the focus.
Friend Function HasFocus() As Boolean
    HasFocus = (FocusNow() = Handle)
End Function

Friend Property Get ElementIndex() As Long
    ElementIndex = mElement - 1
End Property

Friend Property Let ElementIndex(ByVal NewIndex As Long)
    mElement = NewIndex + 1
End Property

Friend Property Get ByCode() As Boolean
    ByCode = mByCode
End Property

Friend Property Let ByCode(ByVal NewValue As Boolean)
    mByCode = NewValue
End Property

Friend Property Get IsGone() As Boolean
    IsGone = mGone
End Property

Friend Property Let IsGone(ByVal NewValue As Boolean)
    mGone = NewValue
End Property

Friend Property Get FormAddress() As LongLong
    FormAddress = mForm
End Property

' It is unloaded alone, its form stays.
Friend Sub Vanish()
    Dim h As LongLong
    h = Handle
    If h <> 0 Then
        If mShown Then mShown = False: ShownChanged
        Unhook
        DropWindow
        Win32.DestroyWindow h
    ElseIf mShown Then
        mShown = False
        ShownChanged
    End If
    VisualAt(mBox).BoxGone ObjPtr(Me)
    mGone = True
End Sub

' Its form is unloaded: what the program made is gone.
Friend Sub FormGone()
    DropWindow
    If mByCode Then mGone = True
End Sub

' The form object is gone.
Friend Sub Orphan()
    mForm = 0
End Sub

' Its defaults.
Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
End Sub

' Its properties are set.
Friend Sub Built()
    mRaw = False
    Build
End Sub

Friend Property Get IsRaw() As Boolean
    IsRaw = mRaw
End Property

Friend Property Get BoxAddress() As LongLong
    BoxAddress = mBox
End Property

' What it stands on, or Nothing while the form has no window.
Friend Function BoxOf() As Visual
    If Not FormOf() Is Nothing Then Set BoxOf = VisualAt(mBox)
End Function

' The edge of the form that it keeps to (Align), 0 for none; and its place there.
Friend Property Get DockedAt() As Long
End Property

Friend Property Get DockRank() As Long
End Property

Friend Sub Dock(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
    If X = mX And Y = mY And W = mW And H = mH Then Exit Sub
    mX = X: mY = Y: mW = W: mH = H
    PlaceChanged
End Sub

' Its window is made.
Friend Sub Build()
End Sub

' Makes the window, one of Windows' own kinds.
Friend Sub MakeNative(ByVal Class As String, ByVal Style As Long, ByVal ExStyle As Long, ByVal Text As String)
    MakeWindow Class, Style, ExStyle, Text, False
End Sub

' What RightToLeft adds to the window's extended style and to its style: WS_EX_RIGHT &H1000, WS_EX_RTLREADING &H2000, WS_EX_LEFTSCROLLBAR &H4000;
' BS_RIGHT &H200.
Friend Property Get SideStyles() As Long
End Property

Friend Property Get SideKind() As Long
End Property

Friend Function SideNow() As Long
    If OwnRight Then SideNow = SideStyles()
End Function

Friend Sub SideTurned()
    TurnWindow
End Sub

Friend Sub TurnWindow()
    Dim bits As LongLong
    bits = SideStyles()
    If Handle = 0 Or bits = 0 Then Exit Sub
    Win32.SetWindowLongPtrW Handle, -20, (Win32.GetWindowLongPtrW(Handle, -20) And Not bits) Or SideNow()
    bits = SideKind()
    If bits <> 0 Then Win32.SetWindowLongPtrW Handle, -16, (Win32.GetWindowLongPtrW(Handle, -16) And Not bits) Or IIf(OwnRight, bits, 0^)
    Win32.SetWindowPos Handle, 0, 0, 0, 0, 0, 55                                 ' SWP_FRAMECHANGED and nothing else
    Win32.InvalidateRect Handle, 0, 1
End Sub

' Own: a window that only UBE knows how to draw.
Friend Sub MakeWindow(ByVal Class As String, ByVal Style As Long, ByVal ExStyle As Long, ByVal Text As String, ByVal Own As Boolean)
    Dim h As LongLong
    If mShown Then Style = Style Or &H10000000                                   ' WS_VISIBLE
    If Not IsOn Then Style = Style Or &H8000000                                  ' WS_DISABLED
    If OwnRight Then Style = Style Or SideKind()
    If [@Handled]("@CARRY", "") Then If Bares > 0 Then If Not BareFormOf(Me) Is Nothing Then FormError 724
    h = Win32.CreateWindowExW(ExStyle Or SideNow(), StrPtr(Class), StrPtr(Text), Style Or &H44000000, ToPixels(mX), ToPixels(mY), ToPixels(mW), ToPixels(mH), _
        VisualAt(mBox).Handle, 0, SysInstance(), 0)                               ' WS_CHILD, WS_CLIPSIBLINGS
    If h = 0 Then RaiseNumber 7
    Handle = h
    MarkWindow h, ObjPtr(Me)
    If Own Then Exit Sub
    If ProjectCarried Then
        NativeProc = Win32.SetWindowLongPtrW(h, -4, AddressOf CountedProc)
    Else
        NativeProc = Win32.SetWindowLongPtrW(h, -4, AddressOf WindowProc)
    End If
    Win32.SendMessageW h, 48, OwnFont.Handle(), 0                                ' WM_SETFONT
End Sub

' Its window alone goes: Windows gets its messages again.
Friend Sub Unhook()
    If NativeProc <> 0 Then Win32.SetWindowLongPtrW Handle, -4, NativeProc
End Sub

' Windows chose another size (whole items of a list). Closed: the height of a list that drops, in pixels; a narrow one tells that of its open list.
Friend Sub ReadSize(Optional ByVal Closed As Long)
    Dim r(0 To 3) As Long
    If Handle = 0 Then Exit Sub
    Win32.GetWindowRect Handle, VarPtr(r(0))
    If r(2) <= r(0) And Closed > 0 Then r(3) = r(1) + Closed
    If r(2) - r(0) <> ToPixels(mW) Then mW = ToTwips(r(2) - r(0))
    If r(3) - r(1) <> ToPixels(mH) Then mH = ToTwips(r(3) - r(1))
End Sub

' The form's window goes, and this one with it.
Friend Sub DropWindow()
    ForgetFocus ObjPtr(Me)
    mOver = False
    Handle = 0
    NativeProc = 0
End Sub

Friend Sub Ready()
    If mForm = 0 Then FormError 364
    FormObject(mForm).Ready
    If Not mGone Then Exit Sub
    If mElement > 0 Then FormError 340, mElement - 1
    FormError 364
End Sub

Friend Function StandsOn() As Visual
    Set StandsOn = BoxOf()
End Function

Friend Function FormOf() As Form
    Dim f As Form
    Set f = FormObject(mForm)
    If f Is Nothing Then Exit Function
    If f.Handle <> 0 Then Set FormOf = f
End Function

Friend Property Get OwnShown() As Boolean
    OwnShown = mShown
End Property

Friend Property Let OwnShown(ByVal NewShown As Boolean)
    mShown = NewShown
End Property

Friend Property Get OwnTab() As Long
    OwnTab = mTab
End Property

Friend Property Let OwnTab(ByVal NewTab As Long)
    mTab = NewTab
End Property

Friend Property Get StopsTab() As Boolean
    StopsTab = mStop
End Property

Friend Property Get Validates() As Boolean
    Validates = mValidates
End Property

Friend Property Get TwipsLeft() As Long
    TwipsLeft = mX
End Property

Friend Property Get TwipsTop() As Long
    TwipsTop = mY
End Property

Friend Property Get TwipsWidth() As Long
    TwipsWidth = mW
End Property

Friend Property Get TwipsHeight() As Long
    TwipsHeight = mH
End Property

Friend Property Get Layer() As Long
    Layer = mLayer
End Property

Friend Property Let Layer(ByVal NewLayer As Long)
    mLayer = NewLayer
End Property

' What only some have. A button: whether it is the default or the cancel one, no longer being that, its thick border, pressing it.
Friend Property Get IsDefault() As Boolean
End Property

Friend Property Get IsCancel() As Boolean
End Property

Friend Sub NoDefault()
End Sub

Friend Sub NoCancel()
End Sub

Friend Sub ShowDefault(ByVal Thick As Boolean)
End Sub

Friend Sub Press()
End Sub

Friend Sub PressCancel()
    Press
End Sub

' A control without a window: whether nothing of the form shows through it, whether a place on the form (in pixels) is on it, drawing it, the mouse on it.
Friend Function Holds(ByVal X As Long, ByVal Y As Long) As Boolean
End Function

Friend Function Covers(R() As Long) As Boolean
End Function

Friend Sub Draw(ByVal Dc As LongLong)
End Sub

Friend Sub MouseAt(ByVal What As Long, ByVal Button As Integer, ByVal X As Long, ByVal Y As Long)
    RaiseMouse What, Button, X - ToPixels(mX), Y - ToPixels(mY)
End Sub

' It can have the focus now.
Friend Function CanFocus() As Boolean
    If Handle <> 0 Then CanFocus = IsOpen()
End Function

' It is shown and enabled, and so is all that it stands on.
Friend Function IsOpen() As Boolean
    If Not mShown Or Not IsOn Then Exit Function
    If mBox = mForm Then IsOpen = FormObject(mForm).HostIsOpen Else IsOpen = ControlAt(mBox).IsOpen()
End Function

' The text whose underlined letter calls it ("": none), and what that does.
Friend Function AccessText() As String
End Function

Friend Sub AccessPressed(ByVal Alone As Boolean)
End Sub

' PopupMenu: only a Menu can do that.
Friend Sub OpenPopup(ByVal From As Form, ByVal Flags As Long, ByVal X As Long, ByVal Y As Long, ByVal Default As Control)
    FormError 427
End Sub

' Its form got a message from it (WM_COMMAND).
Friend Sub Notify(ByVal Code As Long)
End Sub

' Windows asks for its picture (WM_DRAWITEM), or that of an Item of a list in the rectangle at Place.
Friend Sub DrawFace(ByVal Dc As LongLong, ByVal State As Long, ByVal Item As Long, ByVal Place As LongLong)
End Sub

' The same for a button with today's look, of which Windows would ignore the ForeColor: False when Windows shall draw it. State: 1 pressed,
' 4 disabled, 16 it has the focus, 64 the mouse is on it, 512 the keyboard is used (CDIS_...).
Friend Function DrawInstead(ByVal Dc As LongLong, ByVal State As Long) As Boolean
End Function

' The colors of its text for Windows, and the brush for the rest (WM_CTLCOLOR...).
Friend Function Colors(ByVal Dc As LongLong) As LongLong
    Win32.SetTextColor Dc, RealColor(OwnFore)
    Win32.SetBkColor Dc, RealColor(OwnBack)
    Colors = BackBrush()
End Function

' Validate, when the focus is about to leave it: False when the program keeps it here.
Friend Function RaiseValidate() As Boolean
    RaiseValidate = AskValidate()
End Function

Friend Function AskValidate() As Boolean
    Dim cancel As Boolean
    RaiseEvent Validate(cancel)
    AskValidate = Not cancel
End Function

' Another font or color, or another text.
Friend Sub LooksChanged()
    PutLooks
End Sub

Friend Sub PutLooks()
    If Handle = 0 Then Exit Sub
    Win32.SendMessageW Handle, 48, OwnFont.Handle(), 1
    Win32.InvalidateRect Handle, 0, 1
End Sub

Friend Sub EnabledChanged()
    If Handle = 0 Then Exit Sub
    If Not IsOn Then LeaveFocus
    Win32.EnableWindow Handle, -CLng(IsOn)
End Sub

' It, or something on it, cannot keep the focus: the next control gets it, else the form.
Private Sub LeaveFocus()
    Dim f As Form, ok As Boolean, h As LongLong, v As Visual
    h = FocusNow()
    If h <> Handle Then If Win32.IsChild(Handle, h) = 0 Then Exit Sub
    Set v = VisualOf(h)
    If Not v Is Nothing Then If TypeOf v Is Control Then ok = ControlAt(ObjPtr(v)).RaiseValidate()
    Set f = FormOf()
    If f Is Nothing Then Exit Sub
    If Not f.FocusNext(Me, False) Then GiveFocus f.Handle
End Sub

' It was moved, sized, shown or hidden.
Friend Sub PlaceChanged()
    PutWindow ToPixels(mH)
End Sub

' Its window goes to its place; High: how high it is to be, in pixels.
Friend Sub PutWindow(ByVal High As Long)
    If Handle = 0 Then Exit Sub
    Win32.SetWindowPos Handle, 0, ToPixels(mX), ToPixels(mY), ToPixels(mW), High, 20     ' SWP_NOZORDER, SWP_NOACTIVATE
    If [@Handled]("@CARRY", "") Then If Shapeds > 0 Then ShapeStale VisualAt(mBox)
End Sub

Friend Sub PutSize(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
    If W < 0 Or H < 0 Then RaiseNumber 380
    If X = mX And Y = mY And W = mW And H = mH Then Exit Sub
    mX = X: mY = Y: mW = W: mH = H
    If mRaw Then Exit Sub
    PlaceChanged
    If DockedAt <> 0 Then FormObject(mForm).DockAll
End Sub

' The units of its place: those of what it stands on.
Friend Function Around() As Scales
    Set Around = VisualAt(mBox).Units
End Function

' Where it stands in Controls among those on the same container (Form.AddControl): 0 it has a window or is never seen, 1 it has none, 2 a menu.
Friend Property Get ListRank() As Long
End Property

' It is on Box, or on something that is.
Friend Function StandsIn(ByVal Box As LongLong) As Boolean
    Dim at As LongLong
    at = mBox
    Do Until at = mForm Or at = Box
        at = ControlAt(at).BoxAddress
    Loop
    StandsIn = (at = Box)
End Function

' Its height is what its font makes it.
Friend Property Get FixedHeight() As Boolean
End Property

' A side that the edge of the form decides.
Private Sub CheckDock(ByVal Name As String)
    Dim d As Long
    If mRaw Then Exit Sub
    d = DockedAt
    If d = 0 Then Exit Sub
    If Name = "Width" And d > 2 Then Exit Sub
    If Name = "Height" And d < 3 Then Exit Sub
    FormError 387, Name
End Sub

Friend Sub ShownChanged()
    PutShown
End Sub

' It cannot be without a window.
Friend Property Get NeedsWindow() As Boolean
    NeedsWindow = (Handle <> 0)
End Property

Friend Sub PutShown()
    If Handle = 0 Then Exit Sub
    If Not mShown Then LeaveFocus
    If mShown Then Win32.ShowWindow Handle, 8 Else Win32.ShowWindow Handle, 0
    If [@Handled]("@CARRY", "") Then If Shapeds > 0 Then ShapeStale VisualAt(mBox)
    If DockedAt <> 0 Then FormObject(mForm).DockAll
End Sub

' The left button went up on a control whose Click comes before MouseUp. LeftUp before Click: the button counts as up; True: it was down here. UpAfter then raises
' MouseUp, whatever Click let happen meanwhile: messages that ran, also a whole other click.
Friend Function LeftUp() As Boolean
    LeftUp = (mHeld And 1) <> 0
    mHeld = mHeld And Not 1&
End Function

Friend Sub UpAfter(ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr)
    Dim again As Long, k As Boolean
    again = mHeld And 1
    mHeld = mHeld Or 1
    k = NativeMessage(514, W, L, Result)
    mHeld = mHeld Or again
End Sub

' The messages of a window of Windows' own kinds: the mouse, the focus, and what all share. A program's Validate may stop a click
' on another control than the one with the focus.
Friend Function NativeMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim f As Form, x As Long, y As Long, turn As Single, was As Single, drags As Long
    Select Case Msg
    Case 512 To 521                                ' the mouse: WM_MOUSEMOVE to WM_MBUTTONDBLCLK
        Set f = FormOf()
        If f Is Nothing Then Exit Function
        x = PlaceIn(L, 0): y = PlaceIn(L, 16)
        TipMouse Handle, ObjPtr(Me), mTip, Msg, W, L
        Select Case Msg
        Case 512
            If Not mOver Then mOver = True: AskLeave Handle: RaiseOver True: If Handle = 0 Then NativeMessage = True: Exit Function
            If [@Handled]("Visual", "MouseHover") Then HoverMove Handle, ObjPtr(Me), x, y
            If mHeld <> 0 Then If HeldButtons(W) = 0 Then mHeld = 0          ' (it went up where nobody told: over a message box)
            drags = DragCount
            RaiseMouse 1, HeldButtons(W), x, y
            If Dragging Or DragCount <> drags Then NativeMessage = True: Exit Function
        Case 513, 516, 519                         ' a button down
            If Not f.MayLeave(Me) Then NativeMessage = True: Exit Function
            mHeld = mHeld Or ButtonOf(Msg)
            drags = DragCount
            RaiseMouse 0, ButtonOf(Msg), x, y
            If Dragging Or DragCount <> drags Then ' (its MouseDown says Drag or OLEDrag: it gets the focus, but is not pressed)
                mHeld = 0
                If CanFocus() Then Win32.SetFocus Handle
                NativeMessage = True
                Exit Function
            End If
            ' (Windows itself does that for the left button. The program may have shown a message box meanwhile.)
            If Msg <> 513 And Handle <> 0 Then If Win32.GetCapture() = 0 And Win32.GetKeyState(IIf(Msg = 516, 2, 4)) < 0 Then Win32.SetCapture Handle
        Case 515, 518, 521                         ' twice
            mHeld = mHeld Or ButtonOf(Msg)
            RaiseDblClick
        Case 514, 517, 520                         ' up (nothing when Validate stopped its going down)
            If (mHeld And ButtonOf(Msg)) = 0 Then NativeMessage = True: Exit Function
            mHeld = mHeld And Not CLng(ButtonOf(Msg))
            If Msg <> 514 And mHeld = 0 Then If Win32.GetCapture() = Handle Then Win32.ReleaseCapture
            RaiseMouse 2, ButtonOf(Msg), x, y
        End Select
        NativeMessage = (Handle = 0)
    Case 675                                       ' WM_MOUSELEAVE
        mOver = False
        If [@Handled]("Visual", "MouseHover") Then HoverGone
        RaiseOver False
        NativeMessage = (Handle = 0)
    Case 673                                       ' WM_MOUSEHOVER
        If [@Handled]("Visual", "MouseHover") Then HoverDone PlaceIn(L, 0), PlaceIn(L, 16): RaiseHover HeldButtons(W), PlaceIn(L, 0), PlaceIn(L, 16)
        NativeMessage = (Handle = 0)
    Case 523 To 525                                ' WM_XBUTTONDOWN, WM_XBUTTONUP, WM_XBUTTONDBLCLK
        If FormOf() Is Nothing Then Exit Function
        RaiseMouse IIf(Msg = 524, 2, 0), SideOf(W), PlaceIn(L, 0), PlaceIn(L, 16)
        NativeMessage = (Handle = 0)
    Case 533                                       ' WM_CAPTURECHANGED: something else took the mouse while a button is down
        If [@Handled]("Visual", "MouseCancel") Then
            If mHeld <> 0 And L <> Handle Then If StillDown(mHeld) Then mHeld = 0: RaiseCancel
            NativeMessage = (Handle = 0)
        End If
    Case 522, 526                                  ' WM_MOUSEWHEEL, WM_MOUSEHWHEEL
        If FormOf() Is Nothing Then Exit Function
        WheelPlace Handle, L, x, y
        turn = Turned(W): was = turn
        RaiseWheel Msg = 526, HeldButtons(W), x, y, turn
        If turn <> was Then W = TurnedBy(W, turn)
        NativeMessage = (turn = 0 Or Handle = 0)
    Case 7                                         ' WM_SETFOCUS
        Set f = FormOf()
        If Not f Is Nothing Then f.FocusOn Me
        FocusCame Handle
    Case Else
        NativeMessage = SharedMessage(Msg, W, L, Result)
    End Select
End Function

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    OnMessage = NativeMessage(Msg, W, L, Result)
End Function

' ---------------------------------------------------------------- the members

Public Property Get Parent() As Object
    Ready
    Set Parent = FormObject(mForm)
End Property

Public Property Get Container() As Object
    Ready
    Set Container = VisualAt(mBox)
End Property

' It goes to another container of the same form, to the same place there.
Public Property Set Container(ByVal NewBox As Object)
    Dim v As Visual, at As LongLong
    Ready
    If NewBox Is Nothing Then FormError 425
    If Not TypeOf NewBox Is Visual Then FormError 425
    Set v = NewBox
    v.Ready
    at = ObjPtr(v)
    If at = mBox Then Exit Property
    If Not v.IsContainer Or ObjPtr(v.FormOf()) <> mForm Then FormError 425
    If at = mForm Then If Not FormObject(mForm).Takes(Me) Then FormError 425
    Do While at <> mForm
        If at = ObjPtr(Me) Then FormError 425
        at = ControlAt(at).BoxAddress
    Loop
    PlaceChanged
    mBox = ObjPtr(v)
    If Handle <> 0 Then Win32.SetParent Handle, v.Handle
    PlaceChanged
End Property

' (Only an element of a control array has an Index.)
Public Property Get Index() As Integer
    Ready
    If mElement = 0 Then FormError 343
    Index = mElement - 1
End Property

Public Property Get hWnd() As LongPtr
    Ready
    hWnd = Handle
End Property

Public Property Get Left() As Single
    Ready
    Left = Around.PlaceX(mX)
End Property

Public Property Let Left(ByVal NewLeft As Single)
    Ready
    If mRaw Then PutSize NewLeft, mY, mW, mH: Exit Property
    CheckDock "Left"
    PutSize Around.TwipsX(NewLeft), mY, mW, mH
End Property

Public Property Get Top() As Single
    Ready
    Top = Around.PlaceY(mY)
End Property

Public Property Let Top(ByVal NewTop As Single)
    Ready
    If mRaw Then PutSize mX, NewTop, mW, mH: Exit Property
    CheckDock "Top"
    PutSize mX, Around.TwipsY(NewTop), mW, mH
End Property

Public Property Get Width() As Single
    Ready
    Width = Around.LengthX(mW)
End Property

Public Property Let Width(ByVal NewWidth As Single)
    Ready
    If mRaw Then PutSize mX, mY, NewWidth, mH: Exit Property
    CheckDock "Width"
    PutSize mX, mY, Around.TwipsWide(NewWidth), mH
End Property

Public Property Get Height() As Single
    Ready
    Height = Around.LengthY(mH)
End Property

Public Property Let Height(ByVal NewHeight As Single)
    Ready
    If mRaw Then PutSize mX, mY, mW, NewHeight: Exit Property
    If FixedHeight Then FormError 383, "Height"
    CheckDock "Height"
    PutSize mX, mY, mW, Around.TwipsHigh(NewHeight)
End Property

Public Sub Move(ByVal Left As Single, Optional Top As Variant, Optional Width As Variant, Optional Height As Variant)
    Dim s As Scales, x As Long, y As Long, w As Long, h As Long, n As Single
    Ready
    Set s = Around
    If FixedHeight Then
        If Not IsMissing(Height) Then
            ' (error 13 comes before this one)
            If Not IsMissing(Top) Then n = CSng(Top)
            If Not IsMissing(Width) Then n = CSng(Width)
            n = CSng(Height)
            FormError 383, "Height"
        End If
    End If
    x = s.TwipsX(Left): y = mY: w = mW: h = mH
    If Not IsMissing(Top) Then y = s.TwipsY(CSng(Top))
    If Not IsMissing(Width) Then w = s.TwipsWide(MoveSize(Width))
    If Not IsMissing(Height) Then h = s.TwipsHigh(MoveSize(Height))
    PutSize x, y, w, h
End Sub

Public Property Get Visible() As Boolean
    Ready
    Visible = mShown
End Property

Public Property Let Visible(ByVal NewVisible As Boolean)
    Ready
    If NewVisible = mShown Then Exit Property
    mShown = NewVisible
    ShownChanged
End Property

Public Property Get TabIndex() As Long
    Ready
    TabIndex = mTab
End Property

Public Property Let TabIndex(ByVal NewIndex As Long)
    Ready
    If NewIndex < 0 Then RaiseNumber 380
    If Handle = 0 And FormObject(mForm).IsMaking Then mTab = NewIndex Else FormObject(mForm).MoveTab Me, NewIndex
End Property

Public Property Get TabStop() As Boolean
    Ready
    TabStop = mStop
End Property

Public Property Let TabStop(ByVal NewStop As Boolean)
    Ready
    mStop = NewStop
End Property

Public Property Get CausesValidation() As Boolean
    Ready
    CausesValidation = mValidates
End Property

Public Property Let CausesValidation(ByVal NewValue As Boolean)
    Ready
    mValidates = NewValue
End Property

' The text that comes up when the mouse rests on it.
Public Property Get ToolTipText() As String
    Ready
    ToolTipText = mTip
End Property

Public Property Let ToolTipText(ByVal NewText As String)
    Ready
    mTip = NewText
End Property

Public Property Get WhatsThisHelpID() As Long
    Ready
    WhatsThisHelpID = mHelpTopic
End Property

Public Property Let WhatsThisHelpID(ByVal NewId As Long)
    Ready
    mHelpTopic = NewId
End Property

Friend Property Get AskedTopic() As Long
    AskedTopic = mHelpTopic
End Property

' Shows the topic WhatsThisHelpID of App.HelpFile.
Public Sub ShowWhatsThis()
    Ready
    If mHelpTopic <> 0 Then OtherWindows.ShowHelp FormObject(mForm).Handle, App.HelpFile, mHelpTopic, True
End Sub

' 1: the left mouse button drags it, and it gets no MouseDown for that button.
Public Property Get DragMode() As Integer
    Ready
    DragMode = mDrag
End Property

Public Property Let DragMode(ByVal NewMode As Integer)
    Ready
    If NewMode < 0 Or NewMode > 1 Then RaiseNumber 380
    mDrag = NewMode
    If NewMode = 1 Then DragProc = AddressOf Drags.DragMessage
End Property

' The pointer while it is dragged; without one, an outline of it.
Public Property Get DragIcon() As StdPicture
    Ready
    If mDragIcon Is Nothing Then Set mDragIcon = NoPicture()
    Set DragIcon = mDragIcon
End Property

Public Property Set DragIcon(ByVal NewIcon As StdPicture)
    Ready
    Set mDragIcon = IconOrNone(NewIcon)
End Property

Public Property Let DragIcon(ByVal NewIcon As StdPicture)
    Set DragIcon = NewIcon
End Property

' Action 1 begins to drag it, 0 stops what is dragged now, 2 drops that.
Public Sub Drag(Optional ByVal Action As Integer = 1)
    Ready
    Select Case Action
    Case 0: Drags.DragEnd
    Case 1
        DragProc = AddressOf Drags.DragMessage
        Drags.DragStart Me
    Case 2: Drags.DropHere
    Case Else: RaiseNumber 5
    End Select
End Sub

' 1: what it holds can be dragged away with the left mouse button.
Public Property Get OLEDragMode() As Integer
    Ready
    OLEDragMode = -CLng(mOleDrags)
End Property

Public Property Let OLEDragMode(ByVal NewMode As Integer)
    Ready
    If NewMode < 0 Or NewMode > 1 Then RaiseNumber 380
    mOleDrags = (NewMode = 1)
    If mOleDrags Then OleProc = AddressOf OleDrag.OleMessage
End Property

Public Sub SetFocus()
    Ready
    If Not CanFocus() Or (Win32.IsWindowVisible(FormObject(mForm).Handle) = 0 And BareFormOf(Me) Is Nothing) Then RaiseNumber 5
    GiveFocus Handle
    If HasFocus() Then FormObject(mForm).FocusOn Me
End Sub

Public Sub ZOrder(Optional Position As Variant)
    Dim p As Long
    Ready
    If Not IsMissing(Position) Then p = Position
    If p < 0 Or p > 1 Then RaiseNumber 5
    ToFront p = 0
End Sub

Friend Sub ToFront(ByVal Front As Boolean)
    If Handle <> 0 Then Win32.SetWindowPos Handle, IIf(Front, 0, 1), 0, 0, 0, 0, 19     ' SWP_NOSIZE, SWP_NOMOVE, SWP_NOACTIVATE
End Sub

Public Sub Refresh()
    Ready
    If Handle = 0 Then Exit Sub
    Win32.InvalidateRect Handle, 0, 1
    Win32.UpdateWindow Handle
End Sub

' ---- DDE

' Its events: What 1 LinkOpen, 2 LinkClose, 3 LinkError, 4 LinkNotify.
Friend Sub LinkSays(ByVal What As Long, ByVal Number As Integer, ByRef Cancel As Integer)
End Sub
