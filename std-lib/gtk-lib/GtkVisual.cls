VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "Name"
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "Ready"
' What every form and control that GTK draws has: GtkForm and GtkControl extend it. Names and meanings are those of VB's own forms.
Option Explicit

Public Event Click()
Public Event DblClick()
Public Event GotFocus()
Public Event LostFocus()
Public Event KeyDown(KeyCode As Integer, Shift As Integer)
' Source: a control that is dragged is here; State 0 it comes, 1 it leaves, 2 it moves. Then it falls here.
Public Event DragOver(Source As GtkControl, X As Single, Y As Single, State As Integer)
Public Event DragDrop(Source As GtkControl, X As Single, Y As Single)
' The same between programs, and with the forms of the other set: what is dragged is in Data. AllowedEffects and Effect: OLEDropEffectConstants.
Public Event OLEStartDrag(Data As DataObject, AllowedEffects As Long)
Public Event OLEDragOver(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
Public Event OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
Public Event OLEGiveFeedback(Effect As Long, DefaultCursors As Boolean)
Public Event OLESetData(Data As DataObject, DataFormat As Integer)
Public Event OLECompleteDrag(Effect As Long)
Public Event KeyPress(KeyAscii As Integer)
Public Event KeyUp(KeyCode As Integer, Shift As Integer)
Public Event MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Public Event MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Public Event MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
Public Event MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
Public Event MouseTilt(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
Public Event MouseEnter()
Public Event MouseLeave()

Private mWidget As LongLong       ' its widget, 0 when it has none
Private mStyleName As String      ' the widget's name in the style sheets, from the first own font or color on
Private mSheet As LongLong        ' the style sheet of that
Private mName As String
Private mTag As String
Private mFore As Long
Private mBack As Long
Private mFontSet As Boolean       ' the program chose something: else all is as the theme has it
Private mForeSet As Boolean
Private mBackSet As Boolean
Private mOn As Boolean            ' Enabled
Private mPointer As Long
Private mMouseIcon As StdPicture
Private mHelp As Long
Private mRight As Boolean
Private mX As Double              ' the mouse, at the last event
Private mY As Double
Private mBound As GtkBinding      ' Nothing: it shows no field of a record
Private mQuiet As Boolean         ' its font follows the theme's
Private mPutting As Boolean       ' its pointer is being set
Private mAgain As Boolean         ' GTK changed it: at the next move of the mouse it is set again
Private mTwice As Boolean         ' the button is down for the second time: no Click after DblClick
Private mDrops As Long            ' OLEDropMode
Private mFace As GtkOleFace       ' it, for OLE drag and drop
Private mHeard As LongLong        ' the widget whose mouse it hears
Private WithEvents mFont As StdFont
Private mPainter As GtkPainter    ' what is drawn on it, from the first use on
Private mWriter As LongLong       ' where its input method puts characters, when it is a text, and GTK's own handler for these
Private mWriterId As LongLong
Private mComposing As Boolean     ' the input method has keys that are no characters yet
Private mGiving As Boolean        ' GTK gets characters
Private mLater As String          ' characters that came while the program waits for another thread, and the timer for them
Private mLaterId As Long
Private mLaterBlock As LongLong

Private Sub Class_Terminate()
    If Not mFace Is Nothing Then mFace.Start 0
    DropSheet
End Sub

' ---------------------------------------------------------------- for std-lib

Friend Property Get Widget() As LongLong
    Widget = mWidget
End Property

Friend Property Let Widget(ByVal NewWidget As LongLong)
    If NewWidget = 0 And Not mPainter Is Nothing Then mPainter.Halt
    mWidget = NewWidget
    DropSheet
    If NewWidget <> 0 Then Exit Property
    mWriter = 0: mComposing = False
    If mLaterId <> 0 Then TimeEnds mLaterId, mLaterBlock: mLaterId = 0
End Property

Friend Property Get OwnName() As String
    OwnName = mName
End Property

Friend Property Let OwnName(ByVal NewName As String)
    mName = NewName
End Property

' What a new one has; also each time its form is loaded.
Friend Sub ResetShared(ByVal ForeColor As Long, ByVal BackColor As Long)
    Dim name As String, points As Double
    DropSheet
    Set mPainter = Nothing
    mFore = ForeColor: mBack = BackColor
    mTag = "": mOn = True: mPointer = 0: mHelp = 0: mRight = False: mDrops = 0
    Set mMouseIcon = Nothing
    GtkFont name, points
    Set mFont = New StdFont
    mFont.Name = name
    mFont.Size = points
    mFontSet = False: mForeSet = False: mBackSet = False
End Sub

Friend Sub CopyShared(ByVal Other As GtkVisual)
    mFore = Other.ForeColor: mBack = Other.BackColor
    mTag = Other.Tag: mOn = Other.Enabled: mPointer = Other.MousePointer: mHelp = Other.HelpContextID: mRight = Other.RightToLeft
    Set mMouseIcon = Other.OwnIcon
    mDrops = Other.OwnDrops
    mFont.Take Other.Font
    mFontSet = Other.HasOwn(1): mForeSet = Other.HasOwn(2): mBackSet = Other.HasOwn(3)
End Sub

Friend Function HasOwn(ByVal What As Long) As Boolean
    Select Case What
    Case 1: HasOwn = mFontSet
    Case 2: HasOwn = mForeSet
    Case 3: HasOwn = mBackSet
    End Select
End Function

Friend Property Get OwnFont() As StdFont
    Set OwnFont = mFont
End Property

Friend Property Get OwnFore() As Long
    OwnFore = mFore
End Property

Friend Property Get OwnBack() As Long
    OwnBack = mBack
End Property

' ---- what is drawn on it

Friend Function Painter() As GtkPainter
    If mPainter Is Nothing Then
        Set mPainter = New GtkPainter
        mPainter.Start Me
        If Area <> 0 And Not IsRaw Then mPainter.Attach
    End If
    Set Painter = mPainter
End Function

Friend Property Get HasPainter() As Boolean
    HasPainter = Not mPainter Is Nothing
End Property

Friend Function Surface() As Canvas
    Set Surface = Painter.Surface
End Function

' It has its widget now.
Friend Sub StartPainter()
    If mPainter Is Nothing And Not WantsPaint Then Exit Sub
    Painter.Attach
End Sub

' The size of what is drawn on, in pixels.
Friend Sub AreaPixels(ByRef Wide As Long, ByRef High As Long)
End Sub

' The program has a Paint event for it.
Friend Property Get WantsPaint() As Boolean
End Property

Friend Sub RaisePaint()
End Sub

Friend Sub PictureIs()
End Sub

' Before anything of it is used: its form is loaded.
Friend Sub Ready()
End Sub

Friend Property Get IsRaw() As Boolean
End Property

Friend Property Get Units() As Scales
End Property

Friend Property Get IsContainer() As Boolean
End Property

' The widget that the controls on it stand on.
Friend Property Get Area() As LongLong
End Property

Friend Function FormOf() As GtkForm
End Function

' The children of one of its areas get their places.
Friend Sub PutPlaces(ByVal What As GtkSignals, ByVal Wide As Long, ByVal High As Long)
End Sub

' The controls on it are to get their places again.
Friend Sub PlacesChanged()
    If Area <> 0 Then gtk_widget_queue_allocate Area
End Sub

Friend Sub EnabledChanged()
End Sub

' What GTK tells (GtkData.Listen). The result, for some: 1: nobody else is to get it.
Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Signal = SharedSignal(What, A, B, C, X, Y)
End Function

Friend Function SharedSignal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Dim d As Single, n As Long, late As String
    If What = sgPress Or What = sgRelease Or What = sgMove Then
        If What = sgPress Then GtkPressed = ObjPtr(Me) Else If What = sgRelease Then GtkPressed = 0
        If GtkDragging <> 0 Then GtkDragMouse What: SharedSignal = 1: Exit Function
        ' OLE drag and drop has the mouse, or had it until the button went up
        If What = sgPress Then GtkCarried = 0
        If GtkCarrying Or GtkCarried > 0 Then
            If What = sgRelease And GtkCarried > 0 Then GtkCarried = GtkCarried - 1
            SharedSignal = 1
            Exit Function
        End If
        FromPlace X, Y
    End If
    Select Case What
    Case sgPress
        mX = X: mY = Y
        If A = 1 And DragsSelf Then GtkDragStart GtkControlAt(ObjPtr(Me)), ObjPtr(Me): SharedSignal = 1: Exit Function
        mTwice = (B And 1) = 0                                       ' (as in VB6 the second press gives DblClick and no MouseDown)
        n = GtkCarries
        If Not mTwice Then RaiseMouse 0, PressedButton(A), ShiftIn(C), X, Y
        If GtkDragging <> 0 Or n <> GtkCarries Then SharedSignal = 1: Exit Function                 ' (its MouseDown says Drag or OLEDrag: it is not pressed)
        If mTwice And mWidget <> 0 Then DoubleClicked
    Case sgRelease
        mX = X: mY = Y
        RaiseMouse 2, PressedButton(A), ShiftIn(C), X, Y
        If A = 1 And mWidget <> 0 And Not mTwice Then If ClicksItself Then Clicked
    Case sgMove
        If mAgain Then mAgain = False: If mPointer <> 0 Or ScreenPointer <> 0 Then PutPointer
        If X = mX And Y = mY Then Exit Function                    ' (GDK tells again when something below the mouse changes)
        mX = X: mY = Y
        RaiseMouse 1, ButtonsIn(C), ShiftIn(C), X, Y
    Case sgDragMove
        If GtkDragging <> 0 Then GtkDragMouse sgMove
    Case sgDragDrop
        If GtkDragging <> 0 Then GtkPressed = 0: GtkDragMouse sgRelease
    Case sgEnter
        RaiseEvent MouseEnter
    Case sgLeave
        RaiseEvent MouseLeave
    Case sgWheel
        If Y <> 0 Then d = -Y: RaiseEvent MouseWheel(ButtonsIn(C), ShiftIn(C), MouseX(mX), MouseY(mY), d): If d = 0 Then SharedSignal = 1
        If X <> 0 Then d = X: RaiseEvent MouseTilt(ButtonsIn(C), ShiftIn(C), MouseX(mX), MouseY(mY), d): If d = 0 Then SharedSignal = 1
    Case sgKeyDown
        If KeyGoes(A, B, C) Then SharedSignal = 1
    Case sgTyped
        If mGiving Then Exit Function
        If GtkHolds Or mLaterId <> 0 Then
            mLater = mLater & GtkText(B)
            If mLaterId = 0 Then mLaterId = TimeStart(ObjPtr(Me), 1, mLaterBlock, sgTypedLater)
        Else
            Comes GtkText(B)
        End If
    Case sgTypedLater
        mLaterId = 0                                                ' (it ends with this answer)
        SysFree mLaterBlock
        late = mLater: mLater = ""
        Comes late
    Case sgComposes, sgComposed
        mComposing = What = sgComposes
    Case sgDraw
        If Not mPainter Is Nothing Then mPainter.Flush
    Case sgPointer
        ' (GTK hides the pointer while the user types, and shows its own again when the mouse moves)
        If Not mPutting Then mAgain = True
    Case sgMapped
        If Not mPainter Is Nothing Then mPainter.Mapped
    Case sgKeyUp
        RaiseKeyUp KeyCodeOf(A, B), ShiftIn(C)
    End Select
End Function

' GTK counts the mouse from inside the padding of a widget, VB from the control's corner.
Friend Sub FromPlace(X As Double, Y As Double)
    Dim k As Long
    If IsContainer Or mHeard = 0 Or Place = 0 Then Exit Sub
    k = gtk_widget_translate_coordinates(mHeard, Place, X, Y, VarPtr(X), VarPtr(Y))
End Sub

' The widget that has exactly the control's place.
Friend Property Get Place() As LongLong
End Property

' Its form sees the keys first with KeyPreview.
Friend Function KeyGoes(ByVal Symbol As Long, ByVal Code As Long, ByVal State As Long) As Boolean
    Dim k As Integer, s As Integer, f As GtkForm, i As Long, typed As String, out As String
    k = KeyCodeOf(Symbol, Code): s = ShiftIn(State) Or ShiftOf(k)                ' (X11 tells the state before the key, VB the one after)
    Set f = FormOf()
    If f Is Nothing Then Exit Function
    If mComposing Then
        ' (the key is the input method's: as in Windows its KeyCode is 229)
        k = 229
        If Not f Is Me Then If f.KeyPreview Then f.RaiseKeyDown k, s
        k = 229
        If mWidget <> 0 Then RaiseEvent KeyDown(k, s)
        KeyGoes = mWidget = 0
        Exit Function
    End If
    typed = TypedText(Symbol, State, Writes)
    If Not f Is Me Then If f.KeyPreview Then f.RaiseKeyDown k, s
    If k <> 0 And mWidget <> 0 Then RaiseEvent KeyDown(k, s)
    If k = 0 Or mWidget = 0 Then KeyGoes = True: ForgetTyping: ForgetKeys: Exit Function
    If (s And 4) <> 0 And (State And &H2000&) = 0 Then Exit Function          ' Alt
    For i = 1 To Len(typed)
        k = KeyAsciiAt(typed, i)
        If Not f Is Me Then If f.KeyPreview Then f.RaiseKeyPress k
        If k <> 0 And mWidget <> 0 Then RaiseEvent KeyPress(k)
        If mWidget = 0 Then KeyGoes = True: Exit Function
        If k <> 0 Then out = out & ChrW$(k)
    Next
    If out = typed Then Exit Function
    KeyGoes = True
    ForgetKeys
    TakeText out
End Function

' For the IDE's designer: a property that only the .frm can set (Name in small letters). False: it is none of those.
Friend Function TakeDesign(ByVal Name As String, ByRef Value As Variant) As Boolean
    If Name = "hasdc" Then HasDC = Value: TakeDesign = True
End Function

' It is a text, which is in Inner.
Friend Sub WritesIn(ByVal Inner As LongLong)
    mWriter = WriterOf(Inner, mWriterId)
    If mWriter = 0 Then Exit Sub
    Listen mWriter, "commit", ObjPtr(Me), sgTyped, 1
    Listen mWriter, "preedit-start", ObjPtr(Me), sgComposes
    Listen mWriter, "preedit-end", ObjPtr(Me), sgComposed
End Sub

' The user can write in it now.
Friend Property Get Writes() As Boolean
    Writes = mWriter <> 0
End Property

Friend Property Get Composing() As Boolean
    Composing = mComposing
End Property

Friend Property Get Giving() As Boolean
    Giving = mGiving
End Property

' The user wrote Text: KeyPress for each character, then GTK gets what the program left of it. (Two units can be one character.)
Private Sub Comes(ByVal Text As String)
    Dim i As Long, k As Integer, out As String, f As GtkForm
    Set f = FormOf()
    If f Is Nothing Then Exit Sub
    For i = 1 To Len(Text)
        k = KeyAsciiAt(Text, i)
        If Not f Is Me Then If f.KeyPreview Then f.RaiseKeyPress k
        If k <> 0 And mWidget <> 0 Then RaiseEvent KeyPress(k)
        If mWidget = 0 Then Exit Sub
        If k <> 0 Then out = out & ChrW$(k)
        If (AscW(Mid$(Text, i, 1)) And &HFC00&) <> &HD800& Or i = Len(Text) Then
            TakeText out
            If mWidget = 0 Then Exit Sub
            out = ""
        End If
    Next
End Sub

' GTK writes Text as if the user had typed it.
Private Sub TakeText(ByVal Text As String)
    If mWriter = 0 Or Not Writes Or Text = "" Then Exit Sub
    If Text = vbCr Then If TakesLines Then Text = vbLf
    If AscW(Text) >= 0 And AscW(Text) < 32 And Text <> vbLf Then Exit Sub
    mGiving = True
    g_signal_handler_unblock mWriter, mWriterId
    g_signal_emit_by_name mWriter, U("commit"), U(Text), 0
    g_signal_handler_block mWriter, mWriterId
    mGiving = False
    Written
End Sub

' It can have more than one line.
Friend Property Get TakesLines() As Boolean
End Property

' GTK has written something: now Change can come.
Friend Sub Written()
End Sub

Private Function ShiftOf(ByVal Key As Long) As Integer
    If Key >= 16 And Key <= 18 Then ShiftOf = Choose(Key - 15, 1, 2, 4)
End Function

' A dead key that its widget remembers counts no more.
Friend Sub ForgetKeys()
    If mWriter <> 0 Then gtk_im_context_reset mWriter
End Sub

Friend Sub RaiseKeyDown(KeyCode As Integer, Shift As Integer)
    RaiseEvent KeyDown(KeyCode, Shift)
End Sub

Friend Sub RaiseKeyPress(KeyAscii As Integer)
    RaiseEvent KeyPress(KeyAscii)
End Sub

Friend Sub RaiseKeyUp(ByVal KeyCode As Integer, ByVal Shift As Integer)
    Dim f As GtkForm
    Set f = FormOf()
    If f Is Nothing Then Exit Sub
    Shift = Shift And Not ShiftOf(KeyCode)
    If Not f Is Me Then If f.KeyPreview Then f.RaiseKeyUp KeyCode, Shift
    If mWidget <> 0 Then RaiseEvent KeyUp(KeyCode, Shift)
End Sub

Friend Sub RaiseDragOver(ByVal Source As GtkControl, ByVal X As Single, ByVal Y As Single, ByVal State As Integer)
    RaiseEvent DragOver(Source, X, Y, State)
End Sub

Friend Sub RaiseDragDrop(ByVal Source As GtkControl, ByVal X As Single, ByVal Y As Single)
    RaiseEvent DragDrop(Source, X, Y)
End Sub

' ---- OLE drag and drop (GtkOle.bas)

Friend Function Face() As GtkOleFace
    If mFace Is Nothing Then Set mFace = New GtkOleFace: mFace.Start ObjPtr(Me)
    Set Face = mFace
End Function

Friend Property Get OwnDrops() As Long
    OwnDrops = mDrops
End Property

' It can take what is dropped on it by itself (OLEDropMode 2).
Friend Property Get DropsAlone() As Boolean
End Property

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

' A press that waited, as it could have become a drag, is one now.
Friend Sub PressNow(ByVal State As LongLong, ByVal X As Double, ByVal Y As Double)
    FromPlace X, Y
    mTwice = False
    mX = X: mY = Y
    RaiseMouse 0, 1, ShiftIn(State), X, Y
End Sub

' DragMode is 1.
Friend Property Get DragsSelf() As Boolean
End Property

Friend Sub RaiseClick()
    If ClickAlters Then Altered
    RaiseEvent Click
End Sub

Friend Sub RaiseGotFocus()
    RaiseEvent GotFocus
End Sub

Friend Sub RaiseLostFocus()
    RaiseEvent LostFocus
End Sub

' The left button went up on it: that is a click, for those without a signal of their own.
Friend Property Get ClicksItself() As Boolean
End Property

Friend Sub Clicked()
    RaiseEvent Click
End Sub

Friend Sub DoubleClicked()
    RaiseEvent DblClick
End Sub

Private Sub RaiseMouse(ByVal What As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Double, ByVal Y As Double)
    Dim px As Single, py As Single
    px = MouseX(X): py = MouseY(Y)
    Select Case What
    Case 0: RaiseEvent MouseDown(Button, Shift, px, py)
    Case 1: RaiseEvent MouseMove(Button, Shift, px, py)
    Case 2: RaiseEvent MouseUp(Button, Shift, px, py)
    End Select
End Sub

' The mouse in the units of what it is on: a form's and a container's own, else twips.
Friend Function MouseX(ByVal X As Double) As Single
    If Units Is Nothing Then MouseX = TwipsOf(X) Else MouseX = Units.PlaceX(TwipsOf(X))
End Function

Friend Function MouseY(ByVal Y As Double) As Single
    If Units Is Nothing Then MouseY = TwipsOf(Y) Else MouseY = Units.PlaceY(TwipsOf(Y))
End Function

' The mouse, the keys and the focus of Widget from now on. What the program has no event for is not asked for.
Friend Sub ListenTo(ByVal Target As LongLong, ByVal Keys As Boolean)
    Dim c As LongLong, own As LongLong, wheel As Boolean
    own = ObjPtr(Me)
    mHeard = Target
    ' (GTK asks the last one first: this one hears of a press after the next one)
    c = gtk_event_controller_legacy_new()
    gtk_event_controller_set_propagation_phase c, IIf(IsContainer, 3, 1)
    Listen c, "event", own, sgPressOver, 6
    gtk_widget_add_controller Target, c
    c = gtk_gesture_click_new()
    gtk_gesture_single_set_button c, 0
    gtk_event_controller_set_propagation_phase c, IIf(IsContainer, 3, 1)        ' GTK_PHASE_TARGET for what others stand on: not what goes on on those; else GTK_PHASE_CAPTURE
    Listen c, "pressed", own, sgPress, 2
    Listen c, "update", own, sgDragMove, 1
    Listen c, "end", own, sgDragDrop, 1
    gtk_widget_add_controller Target, c
    c = gtk_event_controller_legacy_new()
    gtk_event_controller_set_propagation_phase c, IIf(IsContainer, 3, 1)
    Listen c, "event", own, sgRelease, 6
    gtk_widget_add_controller Target, c
    c = gtk_event_controller_motion_new()
    If IsContainer Then gtk_event_controller_set_propagation_phase c, 3  
    Listen c, "motion", own, sgMove, 3
    If [@Handled]("GtkVisual", "MouseEnter") Then Listen c, "enter", own, sgEnter, 3
    If [@Handled]("GtkVisual", "MouseLeave") Then Listen c, "leave", own, sgLeave
    gtk_widget_add_controller Target, c
    If [@Handled]("GtkVisual", "MouseWheel") Then wheel = True
    If [@Handled]("GtkVisual", "MouseTilt") Then wheel = True
    If wheel Then
        c = gtk_event_controller_scroll_new(3)
        gtk_event_controller_set_propagation_phase c, IIf(IsContainer, 2, 1)
        Listen c, "scroll", own, sgWheel, 3
        gtk_widget_add_controller Target, c
    End If
    If Not Keys Then Exit Sub
    c = gtk_event_controller_key_new()
    gtk_event_controller_set_propagation_phase c, 1
    Listen c, "key-pressed", own, sgKeyDown, 4
    Listen c, "key-released", own, sgKeyUp, 4
    gtk_widget_add_controller Target, c
    c = gtk_event_controller_focus_new()
    Listen c, "enter", own, sgFocus
    Listen c, "leave", own, sgBlur
    gtk_widget_add_controller Target, c
End Sub

' ---------------------------------------------------------------- data binding, as in Visual

Friend Property Get Bound() As GtkBinding
    Set Bound = mBound
End Property

Friend Function MakeBound() As GtkBinding
    If mBound Is Nothing Then Set mBound = New GtkBinding: mBound.Start ObjPtr(Me), ""
    Set MakeBound = mBound
End Function

Friend Sub Unbind()
    If mBound Is Nothing Then Exit Sub
    mBound.Leave
    Set mBound = Nothing
End Sub

' The value that shows the field: Empty for no record, Null for a field without one.
Friend Property Get BoundValue() As Variant
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
End Property

' A Click means that this value is another one.
Friend Property Get ClickAlters() As Boolean
End Property

Friend Sub Altered()
    If Not mBound Is Nothing Then mBound.Altered
End Sub

' (Of the .frm.)
Friend Property Let DataSourceName(ByVal NewName As String)
    MakeBound.DataSourceName = NewName
End Property

Friend Function FormatHere() As StdDataFormat
    Set FormatHere = MakeBound.DataFormat
End Function

Public Property Get DataSource() As Object
    Ready
    If Not mBound Is Nothing Then Set DataSource = mBound.DataSource
End Property

Public Property Set DataSource(ByVal NewSource As Object)
    Ready
    If Not NewSource Is Nothing Or Not mBound Is Nothing Then Set MakeBound.DataSource = NewSource
End Property

Public Property Get DataField() As String
    Ready
    If Not mBound Is Nothing Then DataField = mBound.DataField
End Property

Public Property Let DataField(ByVal NewField As String)
    Ready
    If NewField <> "" Or Not mBound Is Nothing Then MakeBound.DataField = NewField
End Property

Public Property Get DataMember() As String
    Ready
    If Not mBound Is Nothing Then DataMember = mBound.DataMember
End Property

Public Property Let DataMember(ByVal NewMember As String)
    Ready
    If NewMember <> "" Or Not mBound Is Nothing Then MakeBound.DataMember = NewMember
End Property

' The user or the program changed the value: it is written when another record becomes the current one.
Public Property Get DataChanged() As Boolean
    Ready
    If Not mBound Is Nothing Then DataChanged = mBound.DataChanged
End Property

Public Property Let DataChanged(ByVal NewChanged As Boolean)
    Ready
    If Not mBound Is Nothing Then mBound.DataChanged = NewChanged
End Property

Public Property Get DataFormat() As StdDataFormat
    Ready
    Set DataFormat = MakeBound.DataFormat
End Property

Public Property Set DataFormat(ByVal NewFormat As StdDataFormat)
    Ready
    Set MakeBound.DataFormat = NewFormat
End Property

' ---------------------------------------------------------------- how it looks

Private Sub DropSheet()
    If mSheet = 0 Then Exit Sub
    gtk_style_context_remove_provider_for_display gdk_display_get_default(), mSheet
    g_object_unref mSheet
    mSheet = 0
    DropName mStyleName
    mStyleName = ""
End Sub

' The widget that font and colors are for, and the parts of it that have a background of their own (selectors, each beginning with a blank).
Friend Property Get StyledWidget() As LongLong
    StyledWidget = mWidget
End Property

Friend Function BackParts() As String
End Function

' The part that font and text color are for; "-": none, as they are only for what is drawn on it. (Style sheets give them to all that stands in a widget, but
' in VB a control never has those of its form.)
Friend Function InkPart() As String
End Function

' More for its style sheet.
Friend Function MoreStyle() As String
End Function

Friend Sub LooksChanged()
    Dim s As String, w As LongLong, more As String, parts() As String, i As Long
    w = StyledWidget
    If w = 0 Or IsRaw Then Exit Sub
    more = MoreStyle()
    If Not (mFontSet Or mForeSet Or mBackSet Or more <> "" Or mSheet <> 0) Then Exit Sub
    If mStyleName = "" Then
        mStyleName = NewName()
        gtk_widget_set_name w, U(mStyleName)
    End If
    If mFontSet Then
        s = "font-family: """ & Replace(mFont.Name, """", "") & """; font-size: " & Trim$(Str$(mFont.Asked)) & "pt; font-weight: " & mFont.Weight & "; font-style: " & _
            IIf(mFont.Italic, "italic", "normal") & "; text-decoration-line: " & _
            IIf(mFont.Underline, "underline ", "") & IIf(mFont.Strikethrough, "line-through", "") & IIf(mFont.Underline Or mFont.Strikethrough, "", "none") & "; "
    End If
    If mForeSet Then s = s & "color: " & CssColor(mFore) & "; "
    If more <> "" Then more = "#" & mStyleName & " { " & more & "} "
    If s <> "" And InkPart() <> "-" Then s = "#" & mStyleName & InkPart() & " { " & s & "} " & more Else s = more
    If mBackSet Then
        parts = Split("|" & BackParts(), "|")
        For i = 0 To UBound(parts)
            s = s & "#" & mStyleName & parts(i) & " { background: " & CssColor(mBack) & "; } "
        Next
    End If
    If mSheet = 0 Then
        mSheet = gtk_css_provider_new()
        gtk_css_provider_load_from_data mSheet, U(s), -1
        gtk_style_context_add_provider_for_display gdk_display_get_default(), mSheet, 700
    Else
        gtk_css_provider_load_from_data mSheet, U(s), -1
    End If
End Sub

' The desktop has another theme or font, or (Sized) a twip another number of units.
Friend Sub Restyle(ByVal Sized As Boolean)
    RestyleShared Sized
End Sub

Friend Sub RestyleShared(ByVal Sized As Boolean)
    Dim name As String, points As Double
    If mWidget = 0 Then Exit Sub
    If Not mFontSet Then
        GtkFont name, points
        mQuiet = True
        If mFont.Name <> name Then mFont.Name = name
        If mFont.Asked <> points Then mFont.Size = points
        mQuiet = False
    End If
    If Not mPainter Is Nothing Then mPainter.Restyle
    InkChanged
End Sub

' It is at another size because of its font or text (AutoSize).
Friend Sub InkChanged()
End Sub

Private Sub mFont_FontChanged(ByVal PropertyName As String)
    If mQuiet Then Exit Sub                                    ' (it is the theme's, not one that the program set)
    mFontSet = True
    LooksChanged
    InkChanged
End Sub

Friend Sub PutPointer()
    Dim n As String, c As LongLong, ink As LongLong, alone As Boolean, p As Long
    If mWidget = 0 Then Exit Sub
    ink = InkWidget
    p = ScreenPointer
    If p = 0 Then p = mPointer
    If p = 99 Then
        If ScreenPointer = 99 Then c = PointerOf(ScreenIcon) Else c = PointerOf(mMouseIcon)
        If c = 0 Then p = 0                                       ' (an empty picture: as if it were not set)
    End If
    If p = 0 Then
        gtk_widget_set_cursor mWidget, 0
        If ink = 0 Then Exit Sub
        n = "text": alone = True
    Else
        n = PointerName(p)
    End If
    If c = 0 Then c = gdk_cursor_new_from_name(U(n), 0)
    If Not alone Then gtk_widget_set_cursor mWidget, c
    mPutting = True
    If ink <> 0 Then gtk_widget_set_cursor ink, c
    mPutting = False
    If c <> 0 Then g_object_unref c
End Sub

' The widget in it that has a pointer of its own, for text.
Friend Property Get InkWidget() As LongLong
End Property

Friend Sub SideTurned()
    If mWidget <> 0 Then gtk_widget_set_direction mWidget, IIf(mRight, 2, 1)
End Sub

' All that was set before it had a widget.
Friend Sub ShowShared()
    LooksChanged
    If InkWidget <> 0 Then Listen InkWidget, "notify::cursor", ObjPtr(Me), sgPointer, 1
    If mPointer <> 0 Or ScreenPointer <> 0 Then PutPointer
    If mRight Then SideTurned
    If Not mOn Then EnabledChanged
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

Friend Property Get IsOn() As Boolean
    IsOn = mOn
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

Public Property Get ForeColor() As OLE_COLOR
    Ready
    ForeColor = mFore
End Property

Public Property Let ForeColor(ByVal NewColor As OLE_COLOR)
    Ready
    CheckColor NewColor
    mFore = NewColor: mForeSet = True
    If Not mPainter Is Nothing Then mPainter.Recolor
    LooksChanged
End Property

Public Property Get BackColor() As OLE_COLOR
    Ready
    BackColor = mBack
End Property

Public Property Let BackColor(ByVal NewColor As OLE_COLOR)
    Ready
    CheckColor NewColor
    mBack = NewColor: mBackSet = True
    If Not mPainter Is Nothing Then mPainter.Recolor
    LooksChanged
End Property

' What is dropped on it: 0 nothing, 1 its events say, 2 it takes text or a picture by itself.
Public Property Get OLEDropMode() As Integer
    Ready
    OLEDropMode = mDrops
End Property

Public Property Let OLEDropMode(ByVal NewMode As Integer)
    Ready
    If NewMode < 0 Or NewMode > IIf(DropsAlone, 2, 1) Then RaiseNumber 380
    mDrops = NewMode
    If NewMode = 0 Then Exit Property
    GtkOleProc = AddressOf GtkOleWork
    If Not FormOf() Is Nothing Then FormOf().TakesDrops
End Property

' The mouse carries what OLEStartDrag puts in its Data, until it is dropped.
Public Sub OLEDrag()
    Ready
    GtkOleProc = AddressOf GtkOleWork
    GtkOleGo Me, Empty, 0
End Sub

Public Property Get MousePointer() As Integer
    Ready
    MousePointer = mPointer
End Property

Public Property Let MousePointer(ByVal NewPointer As Integer)
    Ready
    If (NewPointer < 0 Or NewPointer > 15) And NewPointer <> 99 Then RaiseNumber 380
    mPointer = NewPointer
    PutPointer
End Property

Friend Property Get OwnPointer() As Long
    OwnPointer = mPointer
End Property

Friend Property Get OwnIcon() As StdPicture
    Set OwnIcon = mMouseIcon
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
    If mPointer = 99 Then PutPointer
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

Public Property Get RightToLeft() As Boolean
    Ready
    RightToLeft = mRight
End Property

Public Property Let RightToLeft(ByVal NewSide As Boolean)
    Ready
    If mRight = NewSide Then Exit Property
    mRight = NewSide
    SideTurned
End Property

Public Property Get Font() As StdFont
    Ready
    Set Font = mFont
End Property

Public Property Set Font(ByVal NewFont As StdFont)
    Ready
    If NewFont Is Nothing Then RaiseNumber 91
    Set mFont = NewFont
    If Not mPainter Is Nothing Then Set mPainter.Font = mFont
    mFont_FontChanged "Name"
End Property

Public Property Get FontName() As String
    Ready
    FontName = mFont.Name
End Property

Public Property Let FontName(ByVal NewName As String)
    Ready
    mFont.Name = NewName
End Property

Public Property Get FontSize() As Single
    Ready
    FontSize = mFont.Asked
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

' ---------------------------------------------------------------- the units of what is drawn on (GtkControl hides these, GtkPictureBox shows them)

Public Property Get ScaleMode() As Integer
    Ready
    ScaleMode = Units.Mode
End Property

Public Property Let ScaleMode(ByVal NewMode As Integer)
    Ready
    Units.Mode = NewMode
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

' ---------------------------------------------------------------- drawing (GtkPainter)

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
    Set Painter.Picture = NewPicture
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

