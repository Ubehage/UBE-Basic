VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Visual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "Name"
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "Ready mFont_FontChanged UnloadNow DropControl AskUnload UnloadAsked Block ShowHere ShowFor RaiseObject !Show"
Attribute VB_Ext_KEY = "Homes", "Loads"
' What every form and control has (vb6-lang/20-forms.md "Common members of forms and controls"): Form and Control extend it.
Option Explicit

Public Event Click()
Public Event DblClick()
Public Event GotFocus()
Public Event LostFocus()
Public Event KeyDown(KeyCode As Integer, Shift As Integer)
Public Event KeyPress(KeyAscii As Integer)
Public Event KeyUp(KeyCode As Integer, Shift As Integer)
Public Event MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Public Event MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Public Event MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
' Source is dragged over it (State 0: it comes, 1: it leaves, 2: it moves) and dropped on it.
Public Event DragOver(Source As Control, X As Single, Y As Single, State As Integer)
Public Event DragDrop(Source As Control, X As Single, Y As Single)
' The same between programs: what is dragged is in Data. AllowedEffects and Effect: OLEDropEffectConstants.
Public Event OLEStartDrag(Data As DataObject, AllowedEffects As Long)
Public Event OLEDragOver(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
Public Event OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
Public Event OLEGiveFeedback(Effect As Long, DefaultCursors As Boolean)
Public Event OLESetData(Data As DataObject, DataFormat As Integer)
Public Event OLECompleteDrag(Effect As Long)
' (VB6 has none of these four. Delta: how many notches, above 0 away from the user, and to the right; 0 set by the program stops it.)
Public Event MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
Public Event MouseTilt(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
Public Event MouseEnter()
Public Event MouseLeave()
' (Nor these: vb6-lang/26-system-events.md "Forms and controls".) The mouse rests on it; a press ends without a MouseUp, as something else took
' the mouse; a menu is asked for with the right button or by key (X and Y are -1 then); F1, or the "?" pointer on it.
Public Event MouseHover(Button As Integer, Shift As Integer, X As Single, Y As Single)
Public Event MouseCancel()
Public Event ContextMenu(X As Single, Y As Single, Cancel As Boolean)
Public Event Help(Cancel As Boolean)
' Fingers and pens that touch it (ID: which one; Pressure: 0 to 1, 0 when the device does not tell; Handled: it does not become the mouse too), and two
' fingers that spread or turn (since the last time; 1 and 0, set by the program, stop it).
Public Event TouchDown(ID As Long, X As Single, Y As Single, Pressure As Single, Pen As Boolean, Handled As Boolean)
Public Event TouchMove(ID As Long, X As Single, Y As Single, Pressure As Single, Pen As Boolean)
Public Event TouchUp(ID As Long, X As Single, Y As Single)
Public Event TouchCancel(ID As Long)
Public Event Zoom(Factor As Single, X As Single, Y As Single)
Public Event Rotate(Degrees As Single, X As Single, Y As Single)
' Every message to its window, before anything else sees it. Handled: nothing else does, and Result is the answer.
Public Event CompositionBegin(Handled As Boolean)
Public Event CompositionChange(Text As String, Cursor As Long)
Public Event CompositionEnd(Text As String)
Public Event WindowMessage(Msg As Long, W As LongPtr, L As LongPtr, Result As LongPtr, Handled As Boolean)

Private mWnd As LongLong          ' its window, 0 when it has none
Private mNative As LongLong       ' what Windows' own control does with a message, 0 for a form
Private mName As String
Private mTag As String
Private mFore As Long
Private mBack As Long
Private mBrush As LongLong        ' of the background; 0 when it is to be made
Private mOn As Boolean            ' Enabled
Private mPointer As Long
Private mHelp As Long
Private mAppearance As Long
Private mRight As Boolean
Private WithEvents mFont As StdFont
Private mSurface As Canvas        ' what is drawn on it, from the first use on
Private mMouseIcon As StdPicture
Private mDrops As Long            ' OLEDropMode
Private mBound As DataBinding     ' Nothing: it shows no field of a record
Private mLink As DdeLink          ' to a value of another program

Private Sub Class_Terminate()
#If LockCheck Then
    If ProjectCarried Then If TypeOf Me Is Control Then CarryGone ObjPtr(Me)
#End If
    If mBrush <> 0 Then Win32.DeleteObject mBrush
End Sub

' ---------------------------------------------------------------- for std-lib: what forms and controls do their own way

' What a new one has; also each time its form is loaded.
Friend Sub ResetShared(ByVal ForeColor As Long, ByVal BackColor As Long)
    mFore = ForeColor
    mBack = BackColor
    DropBrush
    Set mSurface = Nothing
    mTag = "": mOn = True: mPointer = 0: mHelp = 0: mAppearance = 1: mRight = False
    Set mFont = New StdFont
    Set mMouseIcon = Nothing
    mDrops = 0
    BindEnd
End Sub

' The same from another one (Load of a control array's element).
Friend Sub CopyShared(ByVal Other As Visual)
    mFore = Other.OwnFore
    mBack = Other.OwnBack
    DropBrush
    mTag = Other.Tag: mOn = Other.IsOn: mPointer = Other.PointerNow: mHelp = Other.HelpContextID
    mAppearance = Other.OwnAppearance: mRight = Other.RightToLeft
    mFont.Take Other.OwnFont
    Set mMouseIcon = Other.IconNow
    mDrops = Other.OLEDropMode
    If BindProc <> 0 Then BindSays 2, ObjPtr(Other)
    If LinkProc <> 0 Then LinkTells 3, ObjPtr(Other)
End Sub

' ---------------------------------------------------------------- data binding (compiler/DESIGN.md "Data binding")

' It shows no field any more: it begins anew, or is gone.
Friend Sub BindEnd()
    If BindProc <> 0 Then BindSays 4, 0
    If LinkProc <> 0 Then LinkTells 2, 0
End Sub

Private Sub BindSays(ByVal What As Long, ByVal Other As LongLong)
    Dim k As Long
    k = ComCall(BindProc, -1, ObjPtr(Me), What, Other)
End Sub

Friend Property Get Bound() As DataBinding
    Set Bound = mBound
End Property

Friend Function MakeBound() As DataBinding
    If mBound Is Nothing Then Set mBound = New DataBinding: mBound.Start ObjPtr(Me), ""
    Set MakeBound = mBound
End Function

Friend Sub Unbind()
    If mBound Is Nothing Then Exit Sub
    mBound.Leave
    Set mBound = Nothing
End Sub

' It shows the same field as Other, the first element of its array.
Friend Sub BindAs(ByVal Other As Visual)
    If Not Other.Bound Is Nothing Then MakeBound.CopyOf Other.Bound
End Sub

Friend Sub JoinSource(ByVal On1 As Form)
    If Not mBound Is Nothing Then mBound.Join On1
End Sub

' The records that it gives, Nothing: it is no source.
Friend Function FeedFor(ByVal Member As String) As Feed
End Function

' The value that shows the field: Empty for no record, Null for a field without one.
Friend Property Get BoundValue() As Variant
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
End Property

' A Click means that this value is another one.
Friend Property Get ClickAlters() As Boolean
End Property

Friend Sub PropertyAltered(ByVal Name As String)
End Sub

Friend Sub Altered()
    If BindProc <> 0 Then BindSays 0, 0
    If LinkProc <> 0 Then LinkTells 0, 0
End Sub

' (Links.LinkTell)
Friend Sub LinkTells(ByVal What As Long, ByVal Other As LongLong)
    Dim k As Long
    k = ComCall(LinkProc, -1, ObjPtr(Me), What, Other)
End Sub

' (Of the .frm.)
Friend Property Let DataSourceName(ByVal NewName As String)
    MakeBound.DataSourceName = NewName
End Property

Public Property Get DataSource() As Object
    Ready
    If Not Bound Is Nothing Then Set DataSource = Bound.DataSource
End Property

Public Property Set DataSource(ByVal NewSource As Object)
    Ready
    If Not NewSource Is Nothing Or Not Bound Is Nothing Then Set MakeBound.DataSource = NewSource
End Property

Public Property Get DataField() As String
    Ready
    If Not Bound Is Nothing Then DataField = Bound.DataField
End Property

Public Property Let DataField(ByVal NewField As String)
    Ready
    If NewField <> "" Or Not Bound Is Nothing Then MakeBound.DataField = NewField
End Property

Public Property Get DataMember() As String
    Ready
    If Not Bound Is Nothing Then DataMember = Bound.DataMember
End Property

Public Property Let DataMember(ByVal NewMember As String)
    Ready
    If NewMember <> "" Or Not Bound Is Nothing Then MakeBound.DataMember = NewMember
End Property

' The user or the program changed the value: it is written when another record becomes the current one.
Public Property Get DataChanged() As Boolean
    Ready
    If Not Bound Is Nothing Then DataChanged = Bound.DataChanged
End Property

Public Property Let DataChanged(ByVal NewChanged As Boolean)
    Ready
    If Not Bound Is Nothing Then Bound.DataChanged = NewChanged
End Property

Public Property Get DataFormat() As StdDataFormat
    Ready
    Set DataFormat = MakeBound.DataFormat
End Property

Public Property Set DataFormat(ByVal NewFormat As StdDataFormat)
    Ready
    Set MakeBound.DataFormat = NewFormat
End Property

' (Of the .frm.)
Friend Function FormatHere() As StdDataFormat
    Set FormatHere = MakeBound.DataFormat
End Function

' A control without a window that stood on it is gone.
Friend Sub BoxGone(ByVal Address As LongLong)
End Sub

' Before every use of a member: a form that is not loaded is loaded.
Friend Sub Ready()
End Sub

' The form it is on (a form: itself), or Nothing when that is not loaded.
Friend Function FormOf() As Form
End Function

' What it stands on; Nothing for a form.
Friend Function StandsOn() As Visual
End Function

' The text that comes up when the mouse rests on it.
Friend Property Get TipText() As String
End Property

' A message to its window. True: Result is the answer, and nobody else gets it.
Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    OnMessage = SharedMessage(Msg, W, L, Result)
End Function

' The arrow keys move the focus on; Enter presses it (a CommandButton); a key that it needs itself now, though it means something to its form.
Friend Property Get ArrowsMove() As Boolean
End Property

Friend Property Get TakesEnter() As Boolean
End Property

Friend Function KeepsKey(ByVal Key As Long) As Boolean
End Function

' GotFocus has been raised.
Friend Sub FocusSettled()
End Sub

' What Windows does with a message that nobody here deals with (a window without a kind of Windows' own).
Friend Function Rest(ByVal hWnd As LongLong, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Rest = Win32.DefWindowProcW(hWnd, Msg, W, L)
End Function

' The window that its mouse events come from.
Friend Property Get Ground() As LongLong
    Ground = mWnd
End Property

' The control without a window at a place in Ground, in pixels.
Friend Function BoxUnder(ByVal X As Long, ByVal Y As Long) As Control
End Function

' A place of the screen in pixels becomes one in it.
Friend Sub FromScreen(P() As Long)
    Win32.ScreenToClient Ground, VarPtr(P(0))
End Sub

' The mouse button that went down on it means nothing more: something is dragged.
Friend Sub PressGone()
End Sub

' What it draws itself, on its background and under the controls without a window.
Friend Sub PaintFace(ByVal Dc As LongLong)
End Sub

' Paint is over.
Friend Sub FaceDone(ByVal Dc As LongLong)
End Sub

' Another window than its own is its too (the text in a ComboBox): what Windows does with a message there, and OnMessage for it.
Friend Function PartProc(ByVal hWnd As LongLong) As LongLong
End Function

Friend Function PartMessage(ByVal hWnd As LongLong, ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
End Function

' A place inside it in the units of its mouse events.
Friend Function MouseX(ByVal Pixels As Long) As Single
    MouseX = ToTwips(Pixels)
End Function

Friend Function MouseY(ByVal Pixels As Long) As Single
    MouseY = ToTwips(Pixels)
End Function

' Others can stand on it.
Friend Property Get IsContainer() As Boolean
End Property

' A mouse button goes down on it (not on something without a window): False when that is not to be.
Friend Function TakesPress() As Boolean
    TakesPress = True
End Function

' ClipControls: when it has grown Paint draws on all of it, not only where it is new.
Friend Property Get PaintsAll() As Boolean
End Property

' Paint, and what else a new picture and another Appearance mean.
Friend Sub RaisePaint()
End Sub

Friend Sub PictureSet()
End Sub

' Another BackColor; and Cls was called.
Friend Sub GroundChanged()
    LooksChanged
End Sub

Friend Sub Cleared()
End Sub

Friend Sub AppearanceChanged()
End Sub

' Another Appearance gives it other colors.
Friend Property Get ColorsFollow() As Boolean
    ColorsFollow = True
End Property

' Its color, font or text changed.
Friend Sub LooksChanged()
    If mWnd <> 0 Then Spoil 0, True
End Sub

' The area at R (0: all) has to be painted again, Back: with the background, Kids: with all that is on it.
Friend Sub Spoil(ByVal R As LongLong, ByVal Back As Boolean, Optional ByVal Kids As Boolean)
    If Kids Then
        Win32.RedrawWindow Ground, R, 0, 133                      ' RDW_INVALIDATE, RDW_ERASE, RDW_ALLCHILDREN
    ElseIf mWnd <> 0 Then
        Win32.InvalidateRect mWnd, R, -Back
    End If
End Sub

' And at once.
Friend Sub UpdateNow()
    If mWnd <> 0 Then Win32.UpdateWindow mWnd
End Sub

' What is behind it shows (a UserControl with BackStyle 0); its background is that and the picture in memory Memory (0: none).
Friend Property Get SeesThrough() As Boolean
End Property

Friend Sub Beneath(ByVal Dc As LongLong, ByVal Memory As LongLong)
End Sub

' Only what is written from now on looks different, on a form and the like.
Friend Sub InkChanged()
    LooksChanged
End Sub

' The size of its picture in memory, in pixels: the screen's.
Friend Sub ImageSize(ByRef Wide As Long, ByRef High As Long)
    Wide = Win32.GetSystemMetrics(0)
    High = Win32.GetSystemMetrics(1)
End Sub

' What it says of a place in it, in pixels, when it shows what is behind it: HitResultConstants.
Friend Function HitAt(ByVal X As Long, ByVal Y As Long) As Long
    HitAt = 3
End Function

' It wants all of the mouse, or no more.
Friend Sub HoldMouse(ByVal Wanted As Boolean)
    If Wanted Then Win32.SetCapture Ground Else Win32.ReleaseCapture
End Sub

' What is drawn on: its window. (A Printer: its page.)
Friend Function OpenContext() As LongLong
    OpenContext = Win32.GetDC(mWnd)
End Function

Friend Sub CloseContext(ByVal Dc As LongLong)
    Win32.ReleaseDC mWnd, Dc
End Sub

' A Printer: something is drawn on the page; the text goes on on the next one.
Friend Sub Inked()
End Sub

Friend Sub NextSheet()
End Sub

' The font to use for one that the program gives, and for a name.
Friend Function FontFor(ByVal Given As StdFont) As StdFont
    Set FontFor = Given
End Function

Friend Function FaceFor(ByVal Given As String) As String
    If Not mFont.Exists(Given) Then RaiseNumber 380
    FaceFor = Given
End Function

Friend Function Surface() As Canvas
    If mSurface Is Nothing Then
        Set mSurface = New Canvas
        mSurface.Start ObjPtr(Me)
    End If
    Set Surface = mSurface
End Function

Friend Property Get Units() As Scales
    Set Units = Surface.Units
End Property

Friend Sub EnabledChanged()
    If mWnd <> 0 Then Win32.EnableWindow mWnd, -mOn
End Sub

' ---------------------------------------------------------------- for std-lib: the same for all

Friend Property Get Handle() As LongLong
    Handle = mWnd
End Property

Friend Property Let Handle(ByVal NewHandle As LongLong)
    If NewHandle = 0 And Not mSurface Is Nothing Then mSurface.Drop
    mWnd = NewHandle
End Property

Friend Property Get NativeProc() As LongLong
    NativeProc = mNative
End Property

Friend Property Let NativeProc(ByVal NewProc As LongLong)
    mNative = NewProc
End Property

Friend Property Get OwnName() As String
    OwnName = mName
End Property

Friend Property Let OwnName(ByVal NewName As String)
    mName = NewName
End Property

Friend Property Get IsOn() As Boolean
    IsOn = mOn
End Property

Friend Property Get PointerNow() As Long
    PointerNow = mPointer
End Property

Friend Property Get IconNow() As StdPicture
    Set IconNow = mMouseIcon
End Property

Friend Property Get OwnFont() As StdFont
    Set OwnFont = mFont
End Property

Friend Property Get OwnFore() As Long
    OwnFore = mFore
End Property

Friend Property Get OwnBack() As Long
    OwnBack = mBack
End Property

Friend Property Get OwnAppearance() As Long
    OwnAppearance = mAppearance
End Property

' The brush of the background.
Friend Function BackBrush() As LongLong
    If mBrush = 0 Then mBrush = Win32.CreateSolidBrush(RealColor(mBack))
    BackBrush = mBrush
End Function

Friend Sub DropBrush()
    If mBrush <> 0 Then Win32.DeleteObject mBrush
    mBrush = 0
End Sub

Friend Sub RaiseClick()
    If BindProc <> 0 Then BindSays 1, 0
    RaiseEvent Click
End Sub

Friend Sub RaiseDblClick()
    RaiseEvent DblClick
End Sub

Friend Sub RaiseGotFocus()
    RaiseEvent GotFocus
End Sub

Friend Sub RaiseLostFocus()
    RaiseEvent LostFocus
End Sub

Friend Sub RaiseKeyDown(KeyCode As Integer, Shift As Integer)
    RaiseEvent KeyDown(KeyCode, Shift)
End Sub

Friend Sub RaiseKeyPress(KeyAscii As Integer)
    RaiseEvent KeyPress(KeyAscii)
End Sub

Friend Sub RaiseKeyUp(KeyCode As Integer, Shift As Integer)
    RaiseEvent KeyUp(KeyCode, Shift)
End Sub

' What: 0 down, 1 move, 2 up. Px and Py: pixels from its corner.
Friend Sub RaiseMouse(ByVal What As Long, ByVal Button As Integer, ByVal Px As Long, ByVal Py As Long)
    Dim s As Integer, x As Single, y As Single
    s = ShiftNow(): x = MouseX(Px): y = MouseY(Py)
    Select Case What
    Case 0: RaiseEvent MouseDown(Button, s, x, y)
    Case 1: RaiseEvent MouseMove(Button, s, x, y)
    Case 2: RaiseEvent MouseUp(Button, s, x, y)
    End Select
End Sub

' The wheel (Tilt: sideways) at a place in pixels from its corner.
Friend Sub RaiseWheel(ByVal Tilt As Boolean, ByVal Button As Integer, ByVal Px As Long, ByVal Py As Long, ByRef Delta As Single)
    Dim s As Integer
    s = ShiftNow()
    If Tilt Then RaiseEvent MouseTilt(Button, s, MouseX(Px), MouseY(Py), Delta) Else RaiseEvent MouseWheel(Button, s, MouseX(Px), MouseY(Py), Delta)
End Sub

Friend Sub RaiseDragOver(ByVal Source As Control, ByVal X As Single, ByVal Y As Single, ByVal State As Integer)
    RaiseEvent DragOver(Source, X, Y, State)
End Sub

Friend Sub RaiseDragDrop(ByVal Source As Control, ByVal X As Single, ByVal Y As Single)
    RaiseEvent DragDrop(Source, X, Y)
End Sub

Friend Sub RaiseOleStart(ByVal Data As DataObject, ByRef AllowedEffects As Long)
    RaiseEvent OLEStartDrag(Data, AllowedEffects)
End Sub

Friend Sub RaiseOleOver(ByVal Data As DataObject, ByRef Effect As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, _
    ByVal Y As Single, ByVal State As Integer)
    RaiseEvent OLEDragOver(Data, Effect, Button, Shift, X, Y, State)
End Sub

Friend Sub RaiseOleDrop(ByVal Data As DataObject, ByRef Effect As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    RaiseEvent OLEDragDrop(Data, Effect, Button, Shift, X, Y)
End Sub

Friend Sub RaiseOleFeed(ByVal Effect As Long, ByRef DefaultCursors As Boolean)
    RaiseEvent OLEGiveFeedback(Effect, DefaultCursors)
End Sub

Friend Sub RaiseOleSet(ByVal Data As DataObject, ByVal DataFormat As Integer)
    RaiseEvent OLESetData(Data, DataFormat)
End Sub

Friend Sub RaiseOleComplete(ByVal Effect As Long)
    RaiseEvent OLECompleteDrag(Effect)
End Sub

#If GtkControls Then
' For OleCarry (GtkOleFace says it for one that GTK draws): its form is gone; OLEDropMode.
Friend Property Get IsAway() As Boolean
    IsAway = FormOf() Is Nothing
End Property

Friend Property Get DropMode() As Long
    DropMode = mDrops
End Property
#End If

' It can take what is dropped on it by itself (OLEDropMode 2).
Friend Property Get DropsAlone() As Boolean
End Property

' The mouse comes to it or leaves it.
Friend Sub RaiseOver(ByVal Comes As Boolean)
    If Comes Then RaiseEvent MouseEnter Else RaiseEvent MouseLeave
End Sub

Friend Sub RaiseHover(ByVal Button As Integer, ByVal Px As Long, ByVal Py As Long)
    RaiseEvent MouseHover(Button, ShiftNow(), MouseX(Px), MouseY(Py))
End Sub

' What: 0 down (True: the program deals with it), 1 moved, 2 up, 3 it was taken away. X, Y: on the screen.
Friend Function RaiseTouch(ByVal What As Long, ByVal ID As Long, ByVal X As Long, ByVal Y As Long, ByVal Force As Single, ByVal Pen As Boolean) As Boolean
    Dim p(0 To 1) As Long
    p(0) = X: p(1) = Y
    FromScreen p
    Select Case What
    Case 0: RaiseEvent TouchDown(ID, MouseX(p(0)), MouseY(p(1)), Force, Pen, RaiseTouch)
    Case 1: RaiseEvent TouchMove(ID, MouseX(p(0)), MouseY(p(1)), Force, Pen)
    Case 2: RaiseEvent TouchUp(ID, MouseX(p(0)), MouseY(p(1)))
    Case 3: RaiseEvent TouchCancel(ID)
    End Select
End Function

Friend Sub RaisePinch(ByVal IsZoom As Boolean, ByRef By As Single, ByVal X As Long, ByVal Y As Long)
    Dim p(0 To 1) As Long
    p(0) = X: p(1) = Y
    FromScreen p
    If IsZoom Then RaiseEvent Zoom(By, MouseX(p(0)), MouseY(p(1))) Else RaiseEvent Rotate(By, MouseX(p(0)), MouseY(p(1)))
End Sub

' A text in the making with an input method. What: 0 it begins (True: the program shows it itself), 1 it is Text now, 2 Text came of it.
Friend Function RaiseComposition(ByVal What As Long, ByVal Text As String, ByVal Cursor As Long) As Boolean
    Select Case What
    Case 0: RaiseEvent CompositionBegin(RaiseComposition)
    Case 1: RaiseEvent CompositionChange(Text, Cursor)
    Case 2: RaiseEvent CompositionEnd(Text)
    End Select
End Function

' Where Print would write, in pixels, and the font of it; 0: nothing can be printed on it.
Friend Function PenPlace(P() As Long) As LongLong
End Function

Friend Sub RaiseCancel()
    RaiseEvent MouseCancel
End Sub

' True: the program wants no other menu there. ByKey: at no place.
Friend Function RaiseContext(ByVal ByKey As Boolean, ByVal Px As Long, ByVal Py As Long) As Boolean
    If Not ByKey Then RaiseEvent ContextMenu(MouseX(Px), MouseY(Py), RaiseContext): Exit Function
    RaiseEvent ContextMenu(-1, -1, RaiseContext)
    If RaiseContext Then MenuKeyOver = Win32.GetKeyState(121) < 0
End Function

' True: the program has shown help itself.
Friend Function RaiseHelp() As Boolean
    RaiseEvent Help(RaiseHelp)
End Function

Friend Function RaiseMessage(ByRef Msg As Long, ByRef W As LongPtr, ByRef L As LongPtr, ByRef Result As LongPtr) As Boolean
    RaiseEvent WindowMessage(Msg, W, L, Result, RaiseMessage)
End Function

Friend Property Get HelpTopic() As Long
    HelpTopic = mHelp
End Property

' The topic of What's This help (a control).
Friend Property Get AskedTopic() As Long
End Property

' WM_CONTEXTMENU, whose L is a place of the screen, -1 when a key asks. True: it is dealt with.
Private Function MenuAsked(ByVal L As LongLong) As Boolean
    Dim p(0 To 1) As Long, r(0 To 3) As Long
    If (L And &HFFFFFFFF^) = &HFFFFFFFF^ Then
        MenuAsked = RaiseContext(True, 0, 0)
    Else
        p(0) = PlaceIn(L, 0): p(1) = PlaceIn(L, 16)
        Win32.ScreenToClient mWnd, VarPtr(p(0))
        Win32.GetClientRect mWnd, VarPtr(r(0))
        ' (a scroll bar and a title have menus of their own)
        If p(0) < 0 Or p(1) < 0 Or p(0) >= r(2) Or p(1) >= r(3) Then Exit Function
        MenuAsked = RaiseContext(False, p(0), p(1))
    End If
    If mWnd = 0 Then MenuAsked = True
End Function

' The messages that mean the same to all: keys, the pointer.
Friend Function SharedMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim p As Long, f As Form, i As StdPicture
    Select Case Msg
    Case 256 To 262
        SharedMessage = KeyMessage(Msg, W)
    Case 83                                        ' WM_HELP
        SharedMessage = HelpAsked(Me, L)
    Case 123                                       ' WM_CONTEXTMENU
        If [@Handled]("Visual", "ContextMenu") Then SharedMessage = MenuAsked(L)
    Case 581, 582, 583, 588                        ' WM_POINTER...: a finger or a pen
        If [@Handled]("Visual", "TouchDown") Then
            SharedMessage = TouchCame(Me, Msg, W, L)
        ElseIf [@Handled]("Visual", "TouchMove") Then
            SharedMessage = TouchCame(Me, Msg, W, L)
        ElseIf [@Handled]("Visual", "TouchUp") Then
            SharedMessage = TouchCame(Me, Msg, W, L)
        End If
    Case 269, 270, 271                             ' WM_IME_...COMPOSITION
        If [@Handled]("Visual", "CompositionBegin") Then
            SharedMessage = CompositionCame(Me, Msg, L)
        ElseIf [@Handled]("Visual", "CompositionChange") Then
            SharedMessage = CompositionCame(Me, Msg, L)
        ElseIf [@Handled]("Visual", "CompositionEnd") Then
            SharedMessage = CompositionCame(Me, Msg, L)
        ElseIf [@Handled]("Visual", "KeyPress") Then
            If Msg = 269 Then PlaceFor Me
        End If
    Case 281, 282                                  ' WM_GESTURE, WM_GESTURENOTIFY
        If [@Handled]("Visual", "Zoom") Then
            If Msg = 281 Then SharedMessage = GestureCame(Me, L) Else GestureAsked Me
        ElseIf [@Handled]("Visual", "Rotate") Then
            If Msg = 281 Then SharedMessage = GestureCame(Me, L) Else GestureAsked Me
        End If
    Case 32                                        ' WM_SETCURSOR, inside the window
        If (L And 65535) <> 1 Then Exit Function
        p = ScreenPointer: If ProjectCarried Then Set i = ScreenIconNow() Else Set i = ScreenIcon
        If p = 0 Then p = mPointer: Set i = mMouseIcon
        If p = 0 Then Set f = FormOf()
        Do While p = 0
            If f Is Nothing Then Exit Do
            p = f.PointerNow: Set i = f.IconNow
            If f.Host() Is Nothing Then Exit Do
            Set f = f.Host().FormOf()
        Loop
        If p = 99 Then
            If i Is Nothing Then Exit Function
            If i.IsEmpty Then Exit Function
            Win32.SetCursor i.Handle
        ElseIf p = 0 Then
            Exit Function
        Else
            Win32.SetCursor CursorOf(p)
        End If
        Result = 1
        SharedMessage = True
    End Select
End Function

' KeyDown, KeyPress and KeyUp: the form first, when it has KeyPreview. True: the key goes no further.
Private Function KeyMessage(ByVal Msg As Long, ByRef W As LongPtr) As Boolean
    Dim f As Form, k As Integer, s As Integer, was As Integer
    Set f = FormOf()
    If f Is Nothing Then Exit Function
    k = 63
    If W < 32768 Then k = W
    was = k
    s = ShiftNow()
    Select Case Msg
    Case 256, 260                                  ' WM_KEYDOWN, WM_SYSKEYDOWN
        f.KeysAhead Me, 0, k, s
        If k <> 0 And mWnd <> 0 Then RaiseEvent KeyDown(k, s)
    Case 258                                       ' WM_CHAR
        f.KeysAhead Me, 1, k, s
        If k <> 0 And mWnd <> 0 Then RaiseEvent KeyPress(k)
    Case 257, 261                                  ' WM_KEYUP, WM_SYSKEYUP
        f.KeysAhead Me, 2, k, s
        If k <> 0 And mWnd <> 0 Then RaiseEvent KeyUp(k, s)
    Case Else
        Exit Function
    End Select
    If k <> was Then W = k And 65535
    KeyMessage = (k = 0 Or mWnd = 0)
End Function

Private Sub mFont_FontChanged(ByVal PropertyName As String)
    If Not mSurface Is Nothing Then mSurface.Changed
    InkChanged
    Tell 3
End Sub

' UserControls on it hear of a change: 1 BackColor, 2 ForeColor, 3 Font, 4 ScaleUnits, 5 RightToLeft.
Friend Sub Tell(ByVal What As Long)
    If ControlProc <> 0 Then Win32.CallWindowProcW ControlProc, ObjPtr(Me), 1, What, 0
End Sub

' ---------------------------------------------------------------- the members

Public Property Get Name() As String
    Ready
    Name = mName
End Property

Public Property Get Tag() As String
    Ready
    Tag = mTag
End Property

Public Property Let Tag(ByVal NewTag As String)
    Ready
    mTag = NewTag
End Property

Public Property Get BackColor() As Long
    Ready
    BackColor = mBack
End Property

Public Property Let BackColor(ByVal NewColor As Long)
    Ready
    CheckColor NewColor
    mBack = NewColor
    DropBrush
    If Not mSurface Is Nothing Then mSurface.Changed: mSurface.Restart
    GroundChanged
    Tell 1
End Property

Public Property Get ForeColor() As Long
    Ready
    ForeColor = mFore
End Property

Public Property Let ForeColor(ByVal NewColor As Long)
    Ready
    CheckColor NewColor
    mFore = NewColor
    If Not mSurface Is Nothing Then mSurface.Changed
    InkChanged
    Tell 2
End Property

Public Property Get Enabled() As Boolean
    Ready
    Enabled = mOn
End Property

Public Property Let Enabled(ByVal NewEnabled As Boolean)
    Ready
    If NewEnabled = mOn Then Exit Property
    mOn = NewEnabled
    EnabledChanged
End Property

Public Property Get MousePointer() As Integer
    Ready
    MousePointer = mPointer
End Property

Public Property Let MousePointer(ByVal NewPointer As Integer)
    Ready
    If (NewPointer < 0 Or NewPointer > 15) And NewPointer <> 99 Then RaiseNumber 380
    mPointer = NewPointer
    ShowPointer
End Property

' The pointer of MousePointer 99.
Public Property Get MouseIcon() As StdPicture
    Ready
    If mMouseIcon Is Nothing Then Set mMouseIcon = NoPicture()
    Set MouseIcon = mMouseIcon
End Property

Public Property Set MouseIcon(ByVal NewIcon As StdPicture)
    Ready
    Set mMouseIcon = IconOrNone(NewIcon)
    ShowPointer
End Property

Public Property Let MouseIcon(ByVal NewIcon As StdPicture)
    Set MouseIcon = NewIcon
End Property

Public Property Get HelpContextID() As Long
    Ready
    HelpContextID = mHelp
End Property

Public Property Let HelpContextID(ByVal NewId As Long)
    Ready
    mHelp = NewId
End Property

Public Property Get Appearance() As Integer
    Ready
    Appearance = mAppearance
End Property

Public Property Let Appearance(ByVal NewAppearance As Integer)
    Ready
    If NewAppearance < 0 Or NewAppearance > 1 Then RaiseNumber 380
    If NewAppearance = mAppearance Then Exit Property
    mAppearance = NewAppearance
    If ColorsFollow Then
        mBack = IIf(NewAppearance = 0, vbWindowBackground, vbButtonFace)
        mFore = IIf(NewAppearance = 0, vbWindowText, vbButtonText)
        DropBrush
        If Not mSurface Is Nothing Then mSurface.Changed: mSurface.Restart
    End If
    AppearanceChanged
    LooksChanged
End Property

Public Property Get RightToLeft() As Boolean
    Ready
    RightToLeft = mRight
End Property

Public Property Let RightToLeft(ByVal NewSide As Boolean)
    Ready
    If mRight <> NewSide Then mRight = NewSide: SideTurned
    Tell 5
End Property

Friend Property Get OwnRight() As Boolean
    OwnRight = mRight
End Property

' RightToLeft changed.
Friend Sub SideTurned()
End Sub

Public Property Get Font() As StdFont
    Ready
    Set Font = mFont
End Property

Public Property Set Font(ByVal NewFont As StdFont)
    Ready
    If NewFont Is Nothing Then RaiseNumber 91
    Set mFont = FontFor(NewFont)
    If Not mSurface Is Nothing Then mSurface.Changed
    InkChanged
    Tell 3
End Property

Public Property Get FontName() As String
    Ready
    FontName = mFont.Name
End Property

Public Property Let FontName(ByVal NewName As String)
    Ready
    mFont.Name = FaceFor(NewName)
End Property

Public Property Get FontSize() As Single
    Ready
    FontSize = mFont.Size
End Property

Public Property Let FontSize(ByVal NewSize As Single)
    Ready
    mFont.Size = NewSize
End Property

Public Property Get FontBold() As Boolean
    Ready
    FontBold = mFont.Bold
End Property

Public Property Let FontBold(ByVal NewBold As Boolean)
    Ready
    mFont.Bold = NewBold
End Property

Public Property Get FontItalic() As Boolean
    Ready
    FontItalic = mFont.Italic
End Property

Public Property Let FontItalic(ByVal NewItalic As Boolean)
    Ready
    mFont.Italic = NewItalic
End Property

Public Property Get FontUnderline() As Boolean
    Ready
    FontUnderline = mFont.Underline
End Property

Public Property Let FontUnderline(ByVal NewUnderline As Boolean)
    Ready
    mFont.Underline = NewUnderline
End Property

Public Property Get FontStrikethru() As Boolean
    Ready
    FontStrikethru = mFont.Strikethrough
End Property

Public Property Let FontStrikethru(ByVal NewStrike As Boolean)
    Ready
    mFont.Strikethrough = NewStrike
End Property

' ---------------------------------------------------------------- the units of what is drawn on (a control hides these, a PictureBox shows them)

Public Property Get ScaleMode() As Integer
    Ready
    ScaleMode = Units.Mode
End Property

Public Property Let ScaleMode(ByVal NewMode As Integer)
    Ready
    Units.Mode = NewMode
    Tell 4
End Property

Public Property Get ScaleLeft() As Single
    Ready
    ScaleLeft = Units.OriginX
End Property

Public Property Let ScaleLeft(ByVal NewLeft As Single)
    Ready
    Units.OriginX = NewLeft
End Property

Public Property Get ScaleTop() As Single
    Ready
    ScaleTop = Units.OriginY
End Property

Public Property Let ScaleTop(ByVal NewTop As Single)
    Ready
    Units.OriginY = NewTop
End Property

Public Property Get ScaleWidth() As Single
    Ready
    ScaleWidth = Units.SizeX
End Property

Public Property Let ScaleWidth(ByVal NewWidth As Single)
    Ready
    Units.SizeX = NewWidth
End Property

Public Property Get ScaleHeight() As Single
    Ready
    ScaleHeight = Units.SizeY
End Property

Public Property Let ScaleHeight(ByVal NewHeight As Single)
    Ready
    Units.SizeY = NewHeight
End Property

Public Function ScaleX(ByVal Width As Single, Optional FromScale As Variant, Optional ToScale As Variant) As Single
    Ready
    ScaleX = Units.Convert(Width, FromScale, ToScale, False)
End Function

Public Function ScaleY(ByVal Height As Single, Optional FromScale As Variant, Optional ToScale As Variant) As Single
    Ready
    ScaleY = Units.Convert(Height, FromScale, ToScale, True)
End Function

Public Sub Scale(Optional ByVal Flags As Integer, Optional X1 As Variant, Optional Y1 As Variant, Optional X2 As Variant, Optional Y2 As Variant)
    Ready
    Surface.SetScale Flags, X1, Y1, X2, Y2
End Sub

' ---------------------------------------------------------------- drawing (Canvas.cls)

Public Property Get CurrentX() As Single
    Ready
    CurrentX = Surface.PenX
End Property

Public Property Let CurrentX(ByVal NewX As Single)
    Ready
    Surface.PenX = NewX
End Property

Public Property Get CurrentY() As Single
    Ready
    CurrentY = Surface.PenY
End Property

Public Property Let CurrentY(ByVal NewY As Single)
    Ready
    Surface.PenY = NewY
End Property

Public Property Get DrawMode() As Integer
    Ready
    DrawMode = Surface.DrawMode
End Property

Public Property Let DrawMode(ByVal NewMode As Integer)
    Ready
    Surface.DrawMode = NewMode
End Property

Public Property Get DrawStyle() As Integer
    Ready
    DrawStyle = Surface.DrawStyle
End Property

Public Property Let DrawStyle(ByVal NewStyle As Integer)
    Ready
    Surface.DrawStyle = NewStyle
End Property

Public Property Get DrawWidth() As Integer
    Ready
    DrawWidth = Surface.DrawWidth
End Property

Public Property Let DrawWidth(ByVal NewWidth As Integer)
    Ready
    Surface.DrawWidth = NewWidth
End Property

Public Property Get FillStyle() As Integer
    Ready
    FillStyle = Surface.FillStyle
End Property

Public Property Let FillStyle(ByVal NewStyle As Integer)
    Ready
    Surface.FillStyle = NewStyle
End Property

Public Property Get FillColor() As Long
    Ready
    FillColor = Surface.FillColor
End Property

Public Property Let FillColor(ByVal NewColor As Long)
    Ready
    Surface.FillColor = NewColor
End Property

Public Property Get FontTransparent() As Boolean
    Ready
    FontTransparent = Surface.FontTransparent
End Property

Public Property Let FontTransparent(ByVal NewValue As Boolean)
    Ready
    Surface.FontTransparent = NewValue
End Property

Public Property Get AutoRedraw() As Boolean
    Ready
    AutoRedraw = Surface.AutoRedraw
End Property

Public Property Let AutoRedraw(ByVal NewValue As Boolean)
    Ready
    Surface.AutoRedraw = NewValue
End Property

Public Property Get HasDC() As Boolean
    Ready
    HasDC = Surface.HasDC
End Property

Friend Property Let HasDC(ByVal NewValue As Boolean)
    Surface.HasDC = NewValue
End Property

' The picture behind the drawings, at the upper left corner.
Public Property Get Picture() As StdPicture
    Ready
    Set Picture = Surface.Picture
End Property

Public Property Set Picture(ByVal NewPicture As StdPicture)
    Ready
    Set Surface.Picture = NewPicture
    LooksChanged
    PictureSet
End Property

Public Property Let Picture(ByVal NewPicture As StdPicture)
    Set Picture = NewPicture
End Property

' The picture in memory: what AutoRedraw keeps.
Public Property Get Image() As StdPicture
    Ready
    Set Image = Surface.Image
End Property

Public Sub PaintPicture(ByVal Picture As StdPicture, ByVal X1 As Single, ByVal Y1 As Single, Optional Width1 As Variant, Optional Height1 As Variant, _
    Optional X2 As Variant, Optional Y2 As Variant, Optional Width2 As Variant, Optional Height2 As Variant, Optional Opcode As Variant)
    Ready
    Surface.DrawPicture Picture, X1, Y1, Width1, Height1, X2, Y2, Width2, Height2, Opcode
End Sub

Public Property Get hDC() As LongPtr
    Ready
    hDC = Surface.Context
End Property

Public Sub Line(ByVal Flags As Integer, ByVal X1 As Single, ByVal Y1 As Single, ByVal X2 As Single, ByVal Y2 As Single, ByVal Color As Long)
    Ready
    Surface.DrawLine Flags, X1, Y1, X2, Y2, Color
End Sub

Public Sub Circle(ByVal Flags As Integer, ByVal X As Single, ByVal Y As Single, ByVal Radius As Single, ByVal Color As Long, _
    ByVal Start As Single, ByVal Last As Single, ByVal Aspect As Single)
    Ready
    Surface.DrawCircle Flags, X, Y, Radius, Color, Start, Last, Aspect
End Sub

Public Sub PSet(ByVal Flags As Integer, ByVal X As Single, ByVal Y As Single, ByVal Color As Long)
    Ready
    Surface.DrawPoint Flags, X, Y, Color
End Sub

Public Function Point(ByVal X As Single, ByVal Y As Single) As Long
    Ready
    Point = Surface.ColorAt(X, Y)
End Function

Public Sub Cls()
    Ready
    Surface.Clear
    Cleared
End Sub

' Print items: What is what Canvas.PrintAll takes.
Public Sub [@Print](ByVal What As LongLong)
    Ready
    Surface.PrintAll What
End Sub

Public Function TextWidth(ByVal Str As String) As Single
    Ready
    TextWidth = Surface.TextWide(Str)
End Function

Public Function TextHeight(ByVal Str As String) As Single
    Ready
    TextHeight = Surface.TextHigh(Str)
End Function

' 0: nothing can be dropped on it; 1: what is dragged over it and dropped on it gives events; 2: it takes that by itself.
Public Property Get OLEDropMode() As Integer
    Ready
    OLEDropMode = mDrops
End Property

Public Property Let OLEDropMode(ByVal NewMode As Integer)
    Dim f As Form
    Ready
    If NewMode < 0 Or NewMode > IIf(DropsAlone, 2, 1) Then RaiseNumber 380
    mDrops = NewMode
    If NewMode = 0 Then Exit Property
    OleProc = AddressOf OleDrag.OleMessage
    Set f = FormOf()
    If Not f Is Nothing Then Win32.CallWindowProcW OleProc, f.TopForm.Handle, 1, 0, 0
End Property

' The mouse carries what OLEStartDrag puts in its Data, until it is dropped.
Public Sub OLEDrag()
    Ready
    OleProc = AddressOf OleDrag.OleMessage
    OleDrag.Drag Me
End Sub

' ---------------------------------------------------------------- DDE: of a TextBox, Label and PictureBox (vb6-lang/21-controls-a.md "DDE members")

Friend Property Get Link() As DdeLink
    Set Link = mLink
End Property

Private Function MakeLink() As DdeLink
    If mLink Is Nothing Then Set mLink = New DdeLink: mLink.Start ObjPtr(Me)
    Set MakeLink = mLink
End Function

Friend Sub Unlink()
    If mLink Is Nothing Then Exit Sub
    mLink.Leave
    Set mLink = Nothing
End Sub

Friend Sub LinkAs(ByVal Other As Visual)
    If Not Other.Link Is Nothing Then MakeLink.CopyOf Other.Link
End Sub

' The form is there.
Friend Sub JoinLink()
    If Not mLink Is Nothing Then mLink.Join
End Sub

Public Property Get LinkTopic() As String
    Ready
    If Not mLink Is Nothing Then LinkTopic = mLink.Topic
End Property

Public Property Let LinkTopic(ByVal NewTopic As String)
    Ready
    If NewTopic <> "" Or Not mLink Is Nothing Then MakeLink.Topic = NewTopic
End Property

Public Property Get LinkItem() As String
    Ready
    If Not mLink Is Nothing Then LinkItem = mLink.Item
End Property

Public Property Let LinkItem(ByVal NewItem As String)
    Ready
    If NewItem <> "" Or Not mLink Is Nothing Then MakeLink.Item = NewItem
End Property

Public Property Get LinkMode() As Integer
    Ready
    If Not mLink Is Nothing Then LinkMode = mLink.Mode
End Property

Public Property Let LinkMode(ByVal NewMode As Integer)
    Ready
    If NewMode <> 0 Or Not mLink Is Nothing Then MakeLink.Mode = NewMode
End Property

Public Property Get LinkTimeout() As Integer
    Ready
    If mLink Is Nothing Then LinkTimeout = 50 Else LinkTimeout = mLink.Timeout
End Property

Public Property Let LinkTimeout(ByVal NewTime As Integer)
    Ready
    If NewTime <> 50 Or Not mLink Is Nothing Then MakeLink.Timeout = NewTime
End Property

Private Sub NeedLink()
    Ready
    If mLink Is Nothing Then LinkFail 293
End Sub

Public Sub LinkExecute(ByVal Command As String)
    NeedLink
    mLink.Execute Command
End Sub

Public Sub LinkPoke()
    NeedLink
    mLink.Poke
End Sub

Public Sub LinkRequest()
    NeedLink
    mLink.Request
End Sub

' To those who follow it as a source.
Public Sub LinkSend()
    Ready
    If LinkProc <> 0 Then LinkTells 1, 0
End Sub
