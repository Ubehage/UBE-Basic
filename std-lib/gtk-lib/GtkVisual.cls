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
' What every form and control that GTK draws has: GtkForm and GtkControl extend it. Names and meanings are those of VB's own forms.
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
Private mHelp As Long
Private mRight As Boolean
Private mX As Double              ' the mouse, at the last event
Private mY As Double
Private mHeard As LongLong        ' the widget whose mouse it hears
Private WithEvents mFont As StdFont

Private Sub Class_Terminate()
    DropSheet
End Sub

' ---------------------------------------------------------------- for std-lib

Friend Property Get Widget() As LongLong
    Widget = mWidget
End Property

Friend Property Let Widget(ByVal NewWidget As LongLong)
    mWidget = NewWidget
    mStyleName = ""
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
    mFore = ForeColor: mBack = BackColor
    mTag = "": mOn = True: mPointer = 0: mHelp = 0: mRight = False
    GtkFont name, points
    Set mFont = New StdFont
    mFont.Name = name
    mFont.Size = points
    mFontSet = False: mForeSet = False: mBackSet = False
End Sub

Friend Sub CopyShared(ByVal Other As GtkVisual)
    mFore = Other.ForeColor: mBack = Other.BackColor
    mTag = Other.Tag: mOn = Other.Enabled: mPointer = Other.MousePointer: mHelp = Other.HelpContextID: mRight = Other.RightToLeft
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
    Dim d As Single
    If What = sgPress Or What = sgRelease Or What = sgMove Then FromPlace X, Y
    Select Case What
    Case sgPress
        mX = X: mY = Y
        RaiseMouse 0, PressedButton(A), ShiftIn(C), X, Y
        If B = 2 And mWidget <> 0 Then DoubleClicked
    Case sgRelease
        mX = X: mY = Y
        RaiseMouse 2, PressedButton(A), ShiftIn(C), X, Y
        If A = 1 And mWidget <> 0 Then If ClicksItself Then Clicked
    Case sgMove
        If X = mX And Y = mY Then Exit Function                    ' (GDK tells again when something below the mouse changes)
        mX = X: mY = Y
        RaiseMouse 1, ButtonsIn(C), ShiftIn(C), X, Y
    Case sgEnter
        RaiseEvent MouseEnter
    Case sgLeave
        RaiseEvent MouseLeave
    Case sgWheel
        If Y <> 0 Then d = -Y: RaiseEvent MouseWheel(ButtonsIn(C), ShiftIn(C), MouseX(mX), MouseY(mY), d): If d = 0 Then SharedSignal = 1
        If X <> 0 Then d = X: RaiseEvent MouseTilt(ButtonsIn(C), ShiftIn(C), MouseX(mX), MouseY(mY), d): If d = 0 Then SharedSignal = 1
    Case sgKeyDown
        If KeyGoes(A, B, C) Then SharedSignal = 1
    Case sgKeyUp
        RaiseKeyUp KeyCodeOf(A, B), ShiftIn(C)
    End Select
End Function

' GTK counts the mouse from inside the padding of a widget, VB from the control's corner.
Private Sub FromPlace(X As Double, Y As Double)
    Dim k As Long
    If IsContainer Or mHeard = 0 Or Place = 0 Then Exit Sub
    k = gtk_widget_translate_coordinates(mHeard, Place, X, Y, VarPtr(X), VarPtr(Y))
End Sub

' The widget that has exactly the control's place.
Friend Property Get Place() As LongLong
End Property

' Its form sees the keys first with KeyPreview.
Private Function KeyGoes(ByVal Symbol As Long, ByVal Code As Long, ByVal State As Long) As Boolean
    Dim k As Integer, s As Integer, f As GtkForm, ch As Long, was As Long
    k = KeyCodeOf(Symbol, Code): s = ShiftIn(State)
    Set f = FormOf()
    If f Is Nothing Then Exit Function
    If Not f Is Me Then If f.KeyPreview Then f.RaiseKeyDown k, s
    If k <> 0 And mWidget <> 0 Then RaiseEvent KeyDown(k, s)
    If k = 0 Or mWidget = 0 Then KeyGoes = True: Exit Function
    ' the character: also for Ctrl and a letter, as Windows has it
    If Symbol = &HFF0D& Or Symbol = &HFF8D& Then
        ch = 13
    ElseIf Symbol = &HFF1B& Then
        ch = 27
    ElseIf Symbol = &HFF08& Then
        ch = 8
    ElseIf Symbol = &HFF09& Then
        ch = 9
    ElseIf (s And 4) = 0 Or (State And &H2000&) <> 0 Then
        ch = gdk_keyval_to_unicode(Symbol)
        If (s And 2) <> 0 And (State And &H2000&) = 0 Then
            If (ch Or 32) >= 97 And (ch Or 32) <= 122 Then ch = ch And 31 Else ch = 0
        End If
    End If
    If ch = 0 Or ch > 65535 Then Exit Function
    was = ch
    k = IIf(ch > 32767, ch - 65536, ch)
    If Not f Is Me Then If f.KeyPreview Then f.RaiseKeyPress k
    If k <> 0 And mWidget <> 0 Then RaiseEvent KeyPress(k)
    If k = 0 Or mWidget = 0 Then KeyGoes = True: Exit Function
    ch = k And &HFFFF&
    If ch <> was Then TakeCharacter ch: KeyGoes = True
End Function

' The program gave another character than the key.
Friend Sub TakeCharacter(ByVal Character As Long)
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
    If Not f Is Me Then If f.KeyPreview Then f.RaiseKeyUp KeyCode, Shift
    If mWidget <> 0 Then RaiseEvent KeyUp(KeyCode, Shift)
End Sub

Friend Sub RaiseClick()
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
    c = gtk_gesture_click_new()
    gtk_gesture_single_set_button c, 0
    gtk_event_controller_set_propagation_phase c, IIf(IsContainer, 3, 1)        ' GTK_PHASE_TARGET for what others stand on: not what goes on on those; else GTK_PHASE_CAPTURE
    Listen c, "pressed", own, sgPress, 2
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

' ---------------------------------------------------------------- how it looks

Private Sub DropSheet()
    If mSheet = 0 Then Exit Sub
    gtk_style_context_remove_provider_for_display gdk_display_get_default(), mSheet
    g_object_unref mSheet
    mSheet = 0
End Sub

' The widget that font and colors are for, and the parts of it that have a background of their own (selectors, each beginning with a blank).
Friend Property Get StyledWidget() As LongLong
    StyledWidget = mWidget
End Property

Friend Function BackParts() As String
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
    s = "#" & mStyleName & " { " & s & more & "} "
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

' It is at another size because of its font or text (AutoSize).
Friend Sub InkChanged()
End Sub

Private Sub mFont_FontChanged(ByVal PropertyName As String)
    mFontSet = True
    LooksChanged
    InkChanged
End Sub

Friend Sub PutPointer()
    Dim n As String, c As LongLong
    If mWidget = 0 Then Exit Sub
    Select Case mPointer
    Case 0: gtk_widget_set_cursor mWidget, 0: Exit Sub
    Case 1: n = "default"
    Case 2: n = "crosshair"
    Case 3: n = "text"
    Case 5, 15: n = "all-scroll"
    Case 6: n = "nesw-resize"
    Case 7: n = "ns-resize"
    Case 8: n = "nwse-resize"
    Case 9: n = "ew-resize"
    Case 10: n = "n-resize"
    Case 11: n = "wait"
    Case 12: n = "not-allowed"
    Case 13: n = "progress"
    Case 14: n = "help"
    Case Else: n = "default"
    End Select
    c = gdk_cursor_new_from_name(U(n), 0)
    gtk_widget_set_cursor mWidget, c
    If c <> 0 Then g_object_unref c
End Sub

Friend Sub SideTurned()
    If mWidget <> 0 Then gtk_widget_set_direction mWidget, IIf(mRight, 2, 1)
End Sub

' All that was set before it had a widget.
Friend Sub ShowShared()
    LooksChanged
    If mPointer <> 0 Then PutPointer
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
    LooksChanged
End Property

Public Property Get MousePointer() As Integer
    Ready
    MousePointer = mPointer
End Property

Public Property Let MousePointer(ByVal NewPointer As Integer)
    Ready
    If NewPointer < 0 Or NewPointer > 15 Then RaiseNumber 380
    mPointer = NewPointer
    PutPointer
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
