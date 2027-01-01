Attribute VB_Name = "GtkData"
' What the forms and controls that GTK draws share (compiler/DESIGN.md "Controls drawn by GTK"): the start of GTK, what it calls, and the lists.
Option Explicit

' What a signal of GTK means for the object that hears it (GtkVisual.Signal)
Public Enum GtkSignals
    sgClose = 1
    sgActive
    sgPlaces              ' the children of a widget get their places: A its width, B its height
    sgCell                ' the same for the widget that a control is in
    sgPress               ' a mouse button: A which one, B how often; X and Y
    sgRelease
    sgBroken
    sgMove
    sgDragMove            ' the same two while something is dragged: they come from what took the press
    sgDragDrop
    sgEnter
    sgLeave
    sgWheel
    sgKeyDown             ' A the key's symbol, B its code, C the state of Shift, Ctrl and Alt
    sgKeyUp
    sgFormKey             ' the same, before a control of the form gets it
    sgFormPress
    sgFocus
    sgBlur
    sgMnemonic
    sgClicked
    sgChanged
    sgToggled
    sgSelected
    sgActivated
    sgInsert              ' a buffer is to take a text: A the iterator, B the text, C its length; the result 1: it was done here
    sgBind
    sgSetup
    sgScrolled
    sgBarSized
    sgOpened
    sgTimer
    sgSized
    sgDraw                ' what is drawn on it is to be shown (GtkPainter)
    sgMapped
    sgState               ' a button is pressed, or not any more
    sgPointer             ' GTK gave a text another pointer
    sgMenuOpens
    sgMenuCloses
    sgLeft                ' a form of the other set is the active one now
    sgMenusStale          ' GtkMenuBar.Ask
    sgReleased            ' a list: the release that waited for the choice
    sgPressOver           ' a press, after what heard it first
    sgKeysMoved           ' another widget of a form has the keys
    sgTyped               ' B: the characters that the input method has for a text (GtkVisual.WritesIn)
    sgTypedLater          ' the same that waited
    sgComposes            ' the input method begins to put characters together: the keys are its own until the next one
    sgComposed
    sgGroup               ' the user's action on a text, of several changes
    sgGroupEnds
End Enum

Public GtkForms As Collection            ' the loaded forms, in the order of loading
Public GtkActive As LongLong             ' the active form, an address, or 0
Public GtkLast As LongLong               ' the active form or the one that was it last, when no form of the other set was it later (Screen.ActiveForm)
Public GtkFocus As LongLong              ' the control with the focus, or 0
Public GtkPressed As LongLong            ' where a mouse button went down that is still held
Public GtkModal As LongLong              ' the newest form shown modally, or 0
Public GtkAtePress As Boolean            ' the press that is answered now became a drag
Public GtkHeard As LongLong              ' what heard the last press (GtkPressed has it)
Public GtkPresses As Long                ' how many there were since the last drag was over
Private mPressTime As Long               ' when the last was
Public GtkThread As LongLong             ' the thread that called GTK first: only that one may
Private mStarted As Boolean
Private mCell As LongLong                ' the key under which a widget knows its object
Private mNames As Long
Private mUsed() As Long                  ' the numbers of those that are free again
Private mUsedCount As Long
Private mFonts As String                 ' GTK's own font: its name and its size in points
Private mSize As Double
Private mDots As Double                  ' GtkDots, 0 when it is to be read
Private mSettings As Boolean             ' a setting of the desktop is another one now: OnSettings is on its way
Private mTyping As LongLong              ' puts characters together from dead keys, for KeyPress
Private mTyped As String                 ' what it made
Private mKeyEvent As LongLong            ' the event of the key whose signal is answered now
Private mLeft As LongLong                ' what the timer of GtkLeft is told with
Private mLeftId As Long
Private mEvents() As LongLong            ' the events that wait for GTK (GtkCatch), in the order in which they came
Private mEventCount As Long
Private mGiven As LongLong               ' the one of these that GTK gets at this moment
Private mFraming As Boolean              ' GDK makes a frame and has not drawn it yet
Private mHooked As Boolean
Public GtkEventNow As Long               ' what the event is that GTK gets, or had last (GDK_...)
Public GtkInputs As LongLong             ' how many presses and keys came so far
Public GtkReleases As LongLong           ' and how often GTK heard that a button went up
Private mEventOn As LongLong             ' the surface of the last event, and the source of GLib that gave it
Private mTimeWork As LongLong            ' what GLib's timers have in common: their functions
Private mNoHandler As Boolean            ' GTK's handler was not found: said once
Public GtkHolds As Boolean               ' the thread waits for another one and only draws (FormData.FormDoor): keys, the mouse and timers come after it
Private mHeldAny As Boolean              ' some of these came
Private mTimes() As Long                 ' the timers among them, by GLib's numbers
Private mTimeCount As Long
Private mHoldWas As LongLong             ' Runtime.OthersAtModal before GTK

' ---------------------------------------------------------------- the start

Public Sub GtkStart()
    Dim css As LongLong, v(0 To 2) As LongLong
    If mStarted Then
        If GtkThread <> SysThreadId() Then RaiseNumber 5
        Exit Sub
    End If
    ' (calls of other threads come in by a message to the other set's hidden window)
    If ProjectCarried Then GuiStart
    GtkSys.BeforeStart
    gdk_set_allowed_backends U(GtkSys.GtkBackend())
    If gtk_init_check() = 0 Then Err.Raise 5, , "GTK 4 finds no screen"
    mStarted = True
    v(0) = 20                                               ' G_TYPE_BOOLEAN: a TextBox keeps its selection when it gets the focus
    g_object_set_property gtk_settings_get_default(), U("gtk-entry-select-on-focus"), VarPtr(v(0))
    GtkThread = SysThreadId()
    Set GtkForms = New Collection
    g_signal_connect_data gtk_settings_get_default(), U("notify"), AddressOf OnSetting, 0, 0, 0
    css = gtk_css_provider_new()
    ' the sizes that the program gives count, not the smallest ones of the theme
    gtk_css_provider_load_from_data css, U(".ube button, .ube entry, .ube checkbutton, .ube scrolledwindow, .ube scrollbar, .ube dropdown > button { min-height: 0; min-width: 0; } " & _
        ".ube button { padding: 0 4px; } .ube entry { padding: 0 6px; } .ube checkbutton { padding: 0; } .ube frame > label { margin: 0 6px; } " & _
        ".ube .ground { background-color: @theme_bg_color; } .ube .plain { border: none; box-shadow: none; outline: none; background: none; border-radius: 0; } " & _
        ".ube listview > row { padding: 1px 4px; min-height: 0; } .ube listview > row:selected { background-color: @theme_selected_bg_color; color: @theme_selected_fg_color; } .ube gridview > child { padding: 1px 4px; margin: 0; min-height: 0; border-radius: 0; } .ube gridview > child:selected { background-color: @theme_selected_bg_color; color: @theme_selected_fg_color; } .ubelist > contents { padding: 0; } .ube .ubebar { background: currentColor; min-width: 0; min-height: 0; } .ube .ubeframe { border: 1px solid currentColor; min-width: 0; min-height: 0; } .ube textview { padding: 2px 4px; } .ube .edged { border: 1px solid alpha(currentColor, 0.4); }"), -1
    gtk_style_context_add_provider_for_display gdk_display_get_default(), css, 600
    If g_main_context_acquire(0) = 0 Then Err.Raise 5, , "GTK's work belongs to another thread"
    If FormMessage = 0 Then FormMessage = AddressOf PlainMessage
    mHoldWas = OthersAtModal
    OthersAtModal = AddressOf BoxHolds
    GtkSys.GuestStart AddressOf Turn
End Sub

' As Runtime.FormMessage, for a program without other forms.
Private Function PlainMessage(ByVal Block As LongLong, ByVal Msg As LongLong) As Long
    GtkSys.OneMessage Msg
End Function

' GTK's own font.
Public Sub GtkFont(ByRef Name As String, ByRef Points As Double)
    Dim v(0 To 2) As LongLong, i As Long, s As String
    If mFonts = "" Then
        GtkStart
        g_object_get_property gtk_settings_get_default(), U("gtk-font-name"), VarPtr(v(0))
        s = GtkText(g_value_get_string(VarPtr(v(0))))
        g_value_unset VarPtr(v(0))
        i = InStrRev(s, " ")
        If i > 0 Then mSize = Val(Mid$(s, i + 1))
        If mSize <= 0 Then mSize = 10 Else s = Left$(s, i - 1)
        If Right$(s, 1) = "," Then s = Left$(s, Len(s) - 1)
        mFonts = s
        If mFonts = "" Then mFonts = "Sans"
    End If
    Name = mFonts: Points = mSize
End Sub

' ---- the desktop's settings change while the program runs: the theme, light or dark, GTK's font, the size of texts

Private Sub OnSetting(ByVal Settings As LongPtr, ByVal What As LongPtr, ByVal Data As LongPtr)
    Dim id As Long
    If mSettings Then Exit Sub                               ' (a theme is several of them)
    mSettings = True
    id = g_idle_add_full(0, AddressOf OnSettings, 0, 0)
End Sub

Private Function OnSettings(ByVal Data As LongPtr) As Long
    Dim f As GtkForm, was As Double, w As Long
    mSettings = False
    was = GtkDots()
    mDots = 0: mFonts = ""
    w = GtkSys.EnterCode()
    For Each f In GtkForms
        f.Restyle GtkDots() <> was
    Next
    GtkSys.LeaveCode w
End Function

' ---------------------------------------------------------------- places. GTK counts in units: one is GDK's scale of a window in the screen's own pixels, and an inch has
' as many of them as GTK's texts are made for. The size of texts that the user chose is in that number, not in the scale. So a form is as large as its texts need it,
' whatever the two are, and also after a change; the size in twips stays.

Public Function GtkDots() As Double
    Dim v(0 To 2) As LongLong
    If mDots = 0 Then
        v(0) = 24                                            ' G_TYPE_INT
        g_object_get_property gtk_settings_get_default(), U("gtk-xft-dpi"), VarPtr(v(0))
        mDots = MemLong(VarPtr(v(1))) / 1024
        If mDots <= 0 Then mDots = 96                        ' (as GTK does when it has none)
    End If
    GtkDots = mDots
End Function

' How many of the library's pixels (ScreenDpi) a unit has: for drawings and pictures. GTK brings them to the window's own.
Public Function GtkScale() As Double
    GtkScale = ScreenDpi() / GtkDots()
End Function

' How many pixels of the screen a unit has in this window.
Public Function WindowScale(ByVal Window As LongLong) As Long
    WindowScale = gtk_widget_get_scale_factor(Window)
End Function

Public Function UnitsOf(ByVal Twips As Double) As Long
    UnitsOf = Int(Twips * GtkDots() / 1440 + 0.5)
End Function

Public Function TwipsOf(ByVal Units As Double) As Double
    TwipsOf = Units * 1440# / GtkDots()
End Function

' The form that a box or a modal form belongs to: the active one. (One that was just shown hears only later that it is.)
Public Function FrontForm() As GtkForm
    Dim f As GtkForm
    Set f = GtkFormAt(GtkLast)
    If Not f Is Nothing Then If f.CanBeUsed Then Set FrontForm = f: Exit Function
    Set FrontForm = GtkFormAt(GtkActive)
End Function

' ---------------------------------------------------------------- objects by their address

Public Function GtkAt(ByVal Address As LongLong) As GtkVisual
    Dim v As GtkVisual
    If Address = 0 Then Exit Function
    MemLongLong(VarPtr(v)) = Address      ' borrowed
    Set GtkAt = v
    MemLongLong(VarPtr(v)) = 0
End Function

Public Function GtkFormAt(ByVal Address As LongLong) As GtkForm
    Dim f As GtkForm
    If Address = 0 Then Exit Function
    MemLongLong(VarPtr(f)) = Address
    Set GtkFormAt = f
    MemLongLong(VarPtr(f)) = 0
End Function

Public Function GtkControlAt(ByVal Address As LongLong) As GtkControl
    Dim c As GtkControl
    If Address = 0 Then Exit Function
    MemLongLong(VarPtr(c)) = Address
    Set GtkControlAt = c
    MemLongLong(VarPtr(c)) = 0
End Function

' A name for a widget in the style sheets. GTK keeps every name that it once saw, so they are used again.
Public Function NewName() As String
    If mUsedCount > 0 Then
        mUsedCount = mUsedCount - 1
        NewName = "ube" & mUsed(mUsedCount)
    Else
        mNames = mNames + 1
        NewName = "ube" & mNames
    End If
End Function

Public Sub DropName(ByRef Name As String)
    If mUsedCount = 0 Then ReDim mUsed(0 To 15)
    If mUsedCount > UBound(mUsed) Then ReDim Preserve mUsed(0 To mUsedCount * 2)
    mUsed(mUsedCount) = Mid$(Name, 4)
    mUsedCount = mUsedCount + 1
End Sub

' ---------------------------------------------------------------- what GTK calls

' Signal of Widget means What for Owner. Kind: 0 (widget), 1 (widget, parameter), 2 mouse button (gesture, times, x, y),
' 3 (controller, x, y), 4 a key (controller, symbol, code, state), 5 (selection, first item, how many), 6 (controller, event): only a mouse button that goes up
' is told, 7 (buffer, iterator, text, length). (A gesture is silent about that when another one, as that of a button or of a text, has taken the mouse.)
Public Sub Listen(ByVal Widget As LongLong, ByRef Signal As String, ByVal Owner As LongLong, ByVal What As GtkSignals, Optional ByVal Kind As Long)
    Dim p As LongLong, h As LongLong
    ' (GTK gives back one address: a block that says whom and what, freed with the connection)
    p = SysAlloc(16)
    If p = 0 Then RaiseNumber 7
    MemLongLong(p) = Owner
    MemLongLong(p + 8) = What
    Select Case Kind
    Case 0: h = AddressOf OnPlain
    Case 1: h = AddressOf OnOther
    Case 2: h = AddressOf OnButton
    Case 3: h = AddressOf OnPlace
    Case 4: h = AddressOf OnKey
    Case 5: h = AddressOf OnRange
    Case 6: h = AddressOf OnEvent
    Case 7: h = AddressOf OnInsert
    End Select
    h = g_signal_connect_data(Widget, U(Signal), h, p, AddressOf OnGone, 0)
End Sub

Private Sub OnGone(ByVal Data As LongPtr, ByVal Closure As LongPtr)
    SysFree Data
End Sub

' ---- events that wait. GDK gives a form the moves of the mouse while it makes a frame, before it draws, and there is no other frame until that one is done: a
' program that waits in MouseMove or Scroll (DoEvents, MsgBox, a drag) would see its form stand still. So an event that comes inside a frame is given to GTK a moment
' later, from the loop; while the program waits for another thread (GtkHolds) none is given. What comes while others wait goes behind them: GTK hears all in the order in
' which they came, whatever window, menu or list they are for. All others go their way untouched.

' Window has a surface.
Public Sub GtkCatch(ByVal Window As LongLong)
    Dim t As LongLong
    If mHooked Or gtk_native_get_surface(Window) = 0 Then Exit Sub
    mHooked = True
    ' (the first two addresses of an object lead to its type)
    t = MemLongLong(MemLongLong(gtk_native_get_surface(Window)))
    g_signal_add_emission_hook g_signal_lookup(U("event"), t), 0, AddressOf OnAnyEvent, 0, 0
    t = MemLongLong(MemLongLong(gtk_widget_get_frame_clock(Window)))
    g_signal_add_emission_hook g_signal_lookup(U("flush-events"), t), 0, AddressOf OnFrame, 1, 0
    g_signal_add_emission_hook g_signal_lookup(U("resume-events"), t), 0, AddressOf OnFrame, 0, 0
End Sub

' Before GDK gives out the moves of the mouse that it collected (Data 1), and when a frame is done.
Private Function OnFrame(ByVal Hint As LongPtr, ByVal Count As Long, ByVal Values As LongPtr, ByVal Data As LongPtr) As Long
    OnFrame = 1
    mFraming = Data <> 0
End Function

' Before GTK's handler of any surface hears an event: it is blocked while that has to wait.
Private Function OnAnyEvent(ByVal Hint As LongPtr, ByVal Count As Long, ByVal Values As LongPtr, ByVal Data As LongPtr) As Long
    Dim s As LongLong, e As LongLong, w As LongLong, id As LongLong, waits As Boolean, shut As Boolean, k As Long
    OnAnyEvent = 1
    s = MemLongLong(Values + 8): e = MemLongLong(Values + 32)                ' (two values of 24 bytes, each with its type first)
    k = gdk_event_get_event_type(e)
    If e <> mGiven Then
        If k = 2 Or k = 4 Then GtkInputs = GtkInputs + 1                     ' GDK_BUTTON_PRESS, GDK_KEY_PRESS
    End If
    waits = e <> mGiven And (GtkHolds Or mFraming Or mEventCount > 0)
    id = g_object_get_data(s, U("ube-shut"))
    If Not waits Then
        GtkEventNow = k
        If k = 3 Then GtkReleases = GtkReleases + 1                          ' GDK_BUTTON_RELEASE
        If s <> mEventOn Then
            If mEventOn <> 0 Then g_object_unref mEventOn
            mEventOn = g_object_ref(s)
        End If
        If id <> 0 Then g_object_set_data s, U("ube-shut"), 0: If g_signal_handler_is_connected(s, id) <> 0 Then g_signal_handler_unblock s, id
        Exit Function
    End If
    If id <> 0 Then shut = g_signal_handler_is_connected(s, id) <> 0
    If Not shut Then
        w = gtk_native_get_for_surface(s)
        If w = 0 Then Exit Function                                          ' (one of GDK's own, for a drag)
        id = g_signal_handler_find(s, 17, g_signal_lookup(U("event"), MemLongLong(MemLongLong(s))), 0, 0, 0, w)       ' (the one with the window as its data)
        If id = 0 Then
            If Not mNoHandler Then mNoHandler = True: g_return_if_fail_warning U("UBE"), U("GtkData.OnAnyEvent"), U("the handler of GtkNative for GdkSurface::event is there")
            Exit Function
        End If
        g_signal_handler_block s, id
        g_object_set_data s, U("ube-shut"), id
    End If
    KeepEvent e
End Function

' A menu closes now because the mouse was pressed outside it: GDK does that before anybody hears of the press, and often nobody ever does. So no surface tells of an
' event at this moment, and GLib does not serve a timer either (as when the mouse came to another item).
Public Function GtkPressCloses() As Boolean
    Dim s As LongLong
    If mEventOn = 0 Then Exit Function
    If g_signal_get_invocation_hint(mEventOn) <> 0 Then Exit Function
    If mTimeWork = 0 Then
        s = g_timeout_source_new(0)
        mTimeWork = MemLongLong(s + 16)                                      ' GSource.source_funcs
        g_source_unref s
    End If
    s = g_main_current_source()
    If s <> 0 Then GtkPressCloses = MemLongLong(s + 16) <> mTimeWork
End Function

Private Sub KeepEvent(ByVal Ev As LongLong)
    If mEventCount = 0 Then
        ReDim Preserve mEvents(0 To 15)
        AskWaiting
    ElseIf mEventCount > UBound(mEvents) Then
        ReDim Preserve mEvents(0 To 2 * mEventCount - 1)
    End If
    mEvents(mEventCount) = gdk_event_ref(Ev)
    mEventCount = mEventCount + 1
End Sub

Private Sub AskWaiting()
    Dim id As Long
    id = g_idle_add_full(0, AddressOf OnWaiting, 0, 0)       ' (before GTK draws)
End Sub

' The next one. The rest gets a turn of its own: the program's code may have a loop.
Private Function OnWaiting(ByVal Data As LongPtr) As Long
    Dim e As LongLong, s As LongLong, i As Long, was As LongLong
    mFraming = False                                         ' (the loop has its turn: GDK is done, or waits for the screen)
    If mEventCount = 0 Then Exit Function
    If GtkHolds Then mHeldAny = True: Exit Function
    e = mEvents(0)
    mEventCount = mEventCount - 1
    For i = 0 To mEventCount - 1: mEvents(i) = mEvents(i + 1): Next
    If mEventCount > 0 Then AskWaiting
    s = gdk_event_get_surface(e)
    If gdk_surface_get_mapped(s) <> 0 Or gdk_event_get_event_type(e) = 7 Then                                ' GDK_LEAVE_NOTIFY
        was = mGiven: mGiven = e
        g_signal_emit_by_name s, U("event"), e, VarPtr(i)
        mGiven = was
    End If
    gdk_event_unref e
End Function

' The wait is over: what was held back comes now.
Private Sub LetThrough()
    Dim i As Long, s As LongLong
    mHeldAny = False
    If mEventCount > 0 Then AskWaiting
    For i = 0 To mTimeCount - 1
        s = g_main_context_find_source_by_id(0, mTimes(i))
        If s <> 0 Then g_source_set_ready_time s, 0
    Next
    mTimeCount = 0
End Sub

' The program's code may run now: it may have loops of its own.
Private Function Tell(ByVal Data As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Dim v As GtkVisual, w As Long, was As LongLong
    Set v = GtkAt(MemLongLong(Data))
    If v Is Nothing Then Exit Function
    If v.Widget = 0 Then Exit Function                      ' (it goes)
    w = GtkSys.EnterCode()
    If ProjectCarried Then
        was = CarryTurn
        CarryTurn = 0
        Tell = v.Signal(MemLongLong(Data + 8), A, B, C, X, Y)
        CarryTurn = was
    Else
        Tell = v.Signal(MemLongLong(Data + 8), A, B, C, X, Y)
    End If
    GtkSys.LeaveCode w
End Function

Private Function OnPlain(ByVal Widget As LongPtr, ByVal Data As LongPtr) As Long
    OnPlain = Tell(Data, Widget, 0, 0, 0, 0)
End Function

Private Function OnOther(ByVal Widget As LongPtr, ByVal A As LongPtr, ByVal Data As LongPtr) As Long
    OnOther = Tell(Data, Widget, A, 0, 0, 0)
End Function

Private Sub OnButton(ByVal Gesture As LongPtr, ByVal Times As Long, ByVal X As Double, ByVal Y As Double, ByVal Data As LongPtr)
    Dim t As Long
    GtkAtePress = False
    GtkHeard = Gesture
    ' (a press after a drag is a first one, but GTK counts on. The form and the control both hear it, each with a count of its own)
    t = gtk_event_controller_get_current_event_time(Gesture)
    If t <> mPressTime Then mPressTime = t: GtkPresses = GtkPresses + 1
    If Times > GtkPresses Then Times = GtkPresses
    If Times < 1 Then Times = 1
    If Tell(Data, gtk_gesture_single_get_current_button(Gesture), Times, gtk_event_controller_get_current_event_state(Gesture), X, Y) <> 0 Then
        Times = gtk_gesture_set_state(Gesture, 1)            ' GTK_EVENT_SEQUENCE_CLAIMED: nobody else gets it
    End If
End Sub

Private Function OnPlace(ByVal Controller As LongPtr, ByVal X As Double, ByVal Y As Double, ByVal Data As LongPtr) As Long
    OnPlace = Tell(Data, 0, 0, gtk_event_controller_get_current_event_state(Controller), X, Y)
End Function

Private Function OnKey(ByVal Controller As LongPtr, ByVal Symbol As Long, ByVal Code As Long, ByVal State As Long, ByVal Data As LongPtr) As Long
    mKeyEvent = gtk_event_controller_get_current_event(Controller)
    OnKey = Tell(Data, Symbol, Code, State, 0, 0)
End Function

Private Function OnEvent(ByVal Controller As LongPtr, ByVal Ev As LongPtr, ByVal Data As LongPtr) As Long
    Dim x As Double, y As Double, a As Double, b As Double, w As LongLong, n As LongLong, k As Long
    k = gdk_event_get_event_type(Ev)
    ' (OLEDrag in its MouseDown: the button has gone up again, the widget is not to be pressed)
    If MemLongLong(Data + 8) = sgPressOver Then
        If k = 2 And GtkAtePress Then GtkAtePress = False: OnEvent = 1             ' GDK_BUTTON_PRESS
        Exit Function
    End If
    If k <> 3 Then Exit Function                                               ' GDK_BUTTON_RELEASE
    w = gtk_event_controller_get_widget(Controller)
    n = gtk_widget_get_native(w)
    k = gdk_event_get_position(Ev, VarPtr(x), VarPtr(y))
    gtk_native_get_surface_transform n, VarPtr(a), VarPtr(b)
    k = gtk_widget_translate_coordinates(n, w, x - a, y - b, VarPtr(x), VarPtr(y))
    OnEvent = Tell(Data, gdk_button_event_get_button(Ev), 1, gdk_event_get_modifier_state(Ev), x, y)
End Function

Private Sub OnInsert(ByVal Buffer As LongPtr, ByVal Iter As LongPtr, ByVal Text As LongPtr, ByVal Count As Long, ByVal Data As LongPtr)
    If Tell(Data, Iter, Text, Count, 0, 0) <> 0 Then g_signal_stop_emission_by_name Buffer, U("insert-text")
End Sub

Private Sub OnRange(ByVal Model As LongPtr, ByVal First As Long, ByVal Count As Long, ByVal Data As LongPtr)
    First = Tell(Data, First, Count, 0, 0, 0)
End Sub

Private Function OnTime(ByVal Data As LongPtr) As Long
    Dim id As Long, i As Long
    If GtkHolds And MemLongLong(Data + 16) <> 0 Then
        OnTime = 1
        mHeldAny = True
        id = g_source_get_id(g_main_current_source())
        For i = 0 To mTimeCount - 1
            If mTimes(i) = id Then Exit Function
        Next
        If mTimeCount = 0 Then ReDim mTimes(0 To 15)
        If mTimeCount > UBound(mTimes) Then ReDim Preserve mTimes(0 To 2 * mTimeCount - 1)
        mTimes(mTimeCount) = id
        mTimeCount = mTimeCount + 1
        Exit Function
    End If
    OnTime = Tell(Data, 0, 0, 0, 0, 0)
End Function

' Where the input method of the text in Inner puts its characters. GTK's own handler for them, Id, hears nothing from now on but what GtkVisual.TakeText gives it.
Public Function WriterOf(ByVal Inner As LongLong, ByRef Id As LongLong) As LongLong
    Dim list As LongLong, c As LongLong, i As Long
    list = gtk_widget_observe_controllers(Inner)
    Do While i < g_list_model_get_n_items(list) And WriterOf = 0
        c = g_list_model_get_item(list, i)
        If g_type_check_instance_is_a(c, gtk_event_controller_key_get_type()) <> 0 Then WriterOf = gtk_event_controller_key_get_im_context(c)
        g_object_unref c
        i = i + 1
    Loop
    g_object_unref list
    Id = 0
    If WriterOf <> 0 Then Id = g_signal_handler_find(WriterOf, 17, g_signal_lookup(U("commit"), gtk_im_context_get_type()), 0, 0, 0, Inner)       ' (the one with the text as its data)
    If Id <> 0 Then g_signal_handler_block WriterOf, Id: Exit Function
    WriterOf = 0
    g_return_if_fail_warning U("UBE"), U("GtkData.WriterOf"), U("the text has a handler for GtkIMContext::commit")
End Function

' The characters that the key of this signal gives, for what has no input method; none for a dead key, and with the next key both come as one. Written: the widget is
' a text, whose characters come from its input method: only those of the keys that write nothing. To be asked before the program's code runs: the event is gone after it.
Public Function TypedText(ByVal Symbol As Long, ByVal State As Long, ByVal Written As Boolean) As String
    Dim ch As Long, ctrl As Boolean, grow As Long
    ctrl = (State And 4) <> 0 And (State And &H2000&) = 0
    If Not ctrl And Not Written And mKeyEvent <> 0 Then
        If mTyping = 0 Then
            mTyping = gtk_im_context_simple_new()
            grow = g_signal_connect_data(mTyping, U("commit"), AddressOf OnTyped, 0, 0, 0)
        End If
        mTyped = ""
        If gtk_im_context_filter_keypress(mTyping, mKeyEvent) <> 0 Then TypedText = mTyped: Exit Function
    End If
    Select Case Symbol
    Case &HFF0D&, &HFF8D&: ch = 13
    Case &HFF1B&: ch = 27
    Case &HFF08&: ch = 8
    Case &HFF09&: ch = 9
    Case Else
        If Written And Not ctrl Then Exit Function
        ch = gdk_keyval_to_unicode(Symbol)
        ' the character: also for Ctrl and a letter, as Windows has it
        If ctrl Then If (ch Or 32) >= 97 And (ch Or 32) <= 122 Then ch = ch And 31 Else ch = 0
    End Select
    If ch > 0 And ch < 65536 Then TypedText = ChrW$(IIf(ch > 32767, ch - 65536, ch))
End Function

Private Sub OnTyped(ByVal Context As LongPtr, ByVal Text As LongPtr, ByVal Data As LongPtr)
    mTyped = mTyped & GtkText(Text)
End Sub

' A dead key before this counts no more.
Public Sub ForgetTyping()
    If mTyping <> 0 Then gtk_im_context_reset mTyping
End Sub

' A timer of GLib's loop for Owner; TimeEnds with its number and block ends it. Every 0: soon, for what the library puts off (that comes also while GtkHolds,
' as drawing waits for it).
Public Function TimeStart(ByVal Owner As LongLong, ByVal Every As Long, ByRef Block As LongLong, Optional ByVal What As GtkSignals = sgTimer) As Long
    Block = SysAlloc(24)
    If Block = 0 Then RaiseNumber 7
    MemLongLong(Block) = Owner
    MemLongLong(Block + 8) = What
    MemLongLong(Block + 16) = Every
    TimeStart = g_timeout_add(Every, AddressOf OnTime, Block)
End Function

Public Sub TimeEnds(ByVal Id As Long, ByVal Block As LongLong)
    Id = g_source_remove(Id)
    SysFree Block
End Sub

' A form of the other set has the focus now. The GtkForm that was the active one hears it in the loop, as those hear theirs.
Public Sub GtkLeft()
    GtkLast = 0
    If GtkActive <> 0 And mLeft = 0 Then mLeftId = TimeStart(GtkActive, 0, mLeft, sgLeft)
End Sub

Public Sub LeftFree()
    SysFree mLeft
    mLeft = 0
End Sub

' The form at Address goes.
Public Sub LeftEnds(ByVal Address As LongLong)
    If mLeft = 0 Then Exit Sub
    If MemLongLong(mLeft) = Address Then TimeEnds mLeftId, mLeft: mLeft = 0
End Sub

' ---- widgets that hold others at the places that the program gives them

' Makes Widget one: Owner hears What when its children are to get their places.
Public Sub MakeArea(ByVal Widget As LongLong, ByVal Owner As LongLong, ByVal What As GtkSignals)
    If mCell = 0 Then mCell = g_strdup(U("ube-owner"))
    g_object_set_data Widget, mCell, Owner + What            ' (addresses of objects are multiples of 8)
    gtk_widget_set_overflow Widget, 1                        ' GTK_OVERFLOW_HIDDEN
    gtk_widget_set_layout_manager Widget, gtk_custom_layout_new(0, AddressOf OnMeasure, AddressOf OnAllocate)
End Sub

' The object of an area, for one of the widgets that it is made of.
Public Function OwnerOf(ByVal Widget As LongLong) As GtkVisual
    Dim p As LongLong
    Do While Widget <> 0
        p = g_object_get_data(Widget, mCell)
        If p <> 0 Then Set OwnerOf = GtkAt(p And -8): Exit Function
        Widget = gtk_widget_get_parent(Widget)
    Loop
End Function

' ---- the order of what stands in an area, from below: its floor, if it has one, those without the focus (GtkControl.IsLight), the rail, the others

Public Function RailOf(ByVal Area As LongLong) As LongLong
    RailOf = g_object_get_data(Area, U("ube-rail"))
    If RailOf <> 0 Then Exit Function
    RailOf = gtk_box_new(0, 0)
    gtk_widget_set_visible RailOf, 0
    gtk_box_append Area, RailOf
    g_object_set_data Area, U("ube-rail"), RailOf
End Function

Public Function FloorOf(ByVal Area As LongLong) As LongLong
    FloorOf = g_object_get_data(Area, U("ube-floor"))
End Function

Public Sub FloorIs(ByVal Area As LongLong, ByVal Floor As LongLong)
    g_object_set_data Area, U("ube-floor"), Floor
End Sub

Private Sub OnMeasure(ByVal Widget As LongPtr, ByVal Way As Long, ByVal ForSize As Long, ByVal Least As LongPtr, ByVal Natural As LongPtr, _
        ByVal LeastBase As LongPtr, ByVal NaturalBase As LongPtr)
    MemLong(Least) = 1
    MemLong(Natural) = 1
End Sub

Private Sub OnAllocate(ByVal Widget As LongPtr, ByVal Wide As Long, ByVal High As Long, ByVal BaseLine As Long)
    Dim v As GtkVisual, p As LongLong
    p = g_object_get_data(Widget, mCell)
    Set v = GtkAt(p And -8)
    If v.Widget <> 0 Then v.PutPlaces p And 7, Wide, High
    GtkPutMark Widget
End Sub

' Widget gets a place in its area; no less than it can be drawn in.
Public Sub PutAt(ByVal Widget As LongLong, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
    Dim a(0 To 3) As Long, n As Long
    If gtk_widget_get_visible(Widget) = 0 Then Exit Sub
    gtk_widget_measure Widget, 0, -1, VarPtr(n), 0, 0, 0
    If W < n Then W = n
    gtk_widget_measure Widget, 1, W, VarPtr(n), 0, 0, 0
    If H < n Then H = n
    a(0) = X: a(1) = Y: a(2) = W: a(3) = H
    gtk_widget_size_allocate Widget, VarPtr(a(0)), -1
End Sub

' ---------------------------------------------------------------- one loop for all

' GtkSys asks this in every loop there is. What: 0 do what waits; 1 how many milliseconds until there is something (-1: no limit), with the
' descriptors that say so at Place (Room of them; how many before them); 2 the windows cannot be used for a while, 3 they can again; 4 the active
' window, to Place; 5 a window that can be used gets the keys (1: there is one); 6 may the program end (1: yes); 7 it ends; 9 how many are loaded.
Private Function Turn(ByVal What As Long, ByVal Place As LongLong) As Long
    Dim f As GtkForm, i As Long, p As Long, wait As Long, x As LongLong
    Select Case What
    Case 0
        If mHeldAny And Not GtkHolds Then LetThrough
        Do While g_main_context_iteration(0, 0) <> 0 And i < 50: i = i + 1: Loop
    Case 1
        i = g_main_context_prepare(0, VarPtr(p))
        MemLongLong(Place) = g_main_context_query(0, p, VarPtr(wait), Place + 8, 16)
        If i <> 0 Or (mHeldAny And Not GtkHolds) Then wait = 0
        Turn = wait
    Case 2, 3
        For Each f In GtkForms: f.Hold What = 2: Next
    Case 4
        Set f = FrontForm()
        If Not f Is Nothing Then x = f.Handle
        If x <> 0 Then MemLongLong(Place) = x
    Case 5
        For i = GtkForms.Count To 1 Step -1
            Set f = GtkForms.At(i)
            If f.CanBeUsed Then f.ComeForward: Turn = 1: Exit Function
        Next
    Case 6
        Turn = 1
        For Each f In GtkForms
            If Not f.AskUnload(2) Then Turn = 0: Exit Function
        Next
    Case 7
        Do While GtkForms.Count > 0
            Set f = GtkForms.At(1)
            f.TearDown
        Loop
    Case 9
        Turn = GtkForms.Count
    End Select
End Function

' A modal form of the other set is about to be shown (A = 1) or has gone (2): Runtime.OthersAtModal. (On Linux Partners.bas has taken its place, which
' asks Turn; there MsgBox and the like come this way too. On Windows they hold all windows of the thread by themselves.)
Private Function BoxHolds(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim f As GtkForm
    If mHoldWas <> 0 Then ObjDefault mHoldWas, A, B
    For Each f In GtkForms: f.Hold A = 1: Next
End Function

' The other forms of the program wait for a modal one that GTK draws: those that do, for FormsGo.
Public Function FormsWait() As Collection
    Dim f As Form
    Set FormsWait = New Collection
    If Loaded Is Nothing Then Exit Function
    For Each f In Loaded
        FormsWait.Put f
        f.Block True
    Next
End Function

Public Sub FormsGo(ByVal Which As Collection)
    Dim f As Form
    For Each f In Which
        If f.IsLoaded Then f.Block False
    Next
End Sub

' ---------------------------------------------------------------- what the compiler calls for a control array

Public Function NewArray(ByVal Owner As GtkForm, ByVal Name As String, ByVal Table As LongLong, ByVal Offset As LongLong) As GtkControlArray
    Dim a As GtkControlArray
    Set a = New GtkControlArray
    a.Start ObjPtr(Owner), Name, Table, Offset
    Owner.AddArray a
    Set NewArray = a
End Function

Public Function ElementForm(ByVal Element As LongLong, ByRef Index As Integer) As GtkForm
    Dim c As GtkControl
    Set c = GtkControlAt(Element)
    Index = c.ElementIndex
    Set ElementForm = GtkFormAt(c.FormAddress)
End Function

' ---------------------------------------------------------------- keys and texts

' Shift 1, Ctrl 2, Alt 4 of a state of GDK; the mouse buttons 1 left, 2 right, 4 middle.
Public Function ShiftIn(ByVal State As Long) As Integer
    If (State And 1) <> 0 Then ShiftIn = 1
    If (State And 4) <> 0 Then ShiftIn = ShiftIn Or 2
    If (State And 8) <> 0 Then ShiftIn = ShiftIn Or 4
End Function

Public Function ButtonsIn(ByVal State As Long) As Integer
    If (State And 256) <> 0 Then ButtonsIn = 1
    If (State And 1024) <> 0 Then ButtonsIn = ButtonsIn Or 2
    If (State And 512) <> 0 Then ButtonsIn = ButtonsIn Or 4
End Function

Public Function PressedButton(ByVal Number As Long) As Integer
    Select Case Number
    Case 1: PressedButton = 1
    Case 2: PressedButton = 4
    Case 3: PressedButton = 2
    Case 8: PressedButton = 8
    Case 9: PressedButton = 16
    End Select
End Function

' The KeyCode of a key with the symbol Symbol (GDK_KEY_...).
Public Function KeyCodeOf(ByVal Symbol As Long, ByVal Code As Long) As Integer
    Select Case Symbol
    Case 48 To 57, 65 To 90, 32: KeyCodeOf = Symbol
    Case 97 To 122: KeyCodeOf = Symbol - 32
    Case &HFF08&: KeyCodeOf = 8
    Case &HFF09&, &HFE20&: KeyCodeOf = 9
    Case &HFF0D&, &HFF8D&: KeyCodeOf = 13
    Case &HFF13&: KeyCodeOf = 19
    Case &HFF14&: KeyCodeOf = 145
    Case &HFF1B&: KeyCodeOf = 27
    Case &HFF50&, &HFF95&: KeyCodeOf = 36
    Case &HFF51&, &HFF96&: KeyCodeOf = 37
    Case &HFF52&, &HFF97&: KeyCodeOf = 38
    Case &HFF53&, &HFF98&: KeyCodeOf = 39
    Case &HFF54&, &HFF99&: KeyCodeOf = 40
    Case &HFF55&, &HFF9A&: KeyCodeOf = 33
    Case &HFF56&, &HFF9B&: KeyCodeOf = 34
    Case &HFF57&, &HFF9C&: KeyCodeOf = 35
    Case &HFF9D&: KeyCodeOf = 12
    Case &HFF61&: KeyCodeOf = 44
    Case &HFF63&, &HFF9E&: KeyCodeOf = 45
    Case &HFF67&: KeyCodeOf = 93
    Case &HFF7F&: KeyCodeOf = 144
    Case &HFFAA&: KeyCodeOf = 106
    Case &HFFAB&: KeyCodeOf = 107
    Case &HFFAD&: KeyCodeOf = 109
    Case &HFFAC&, &HFFAE&: KeyCodeOf = 110
    Case &HFFAF&: KeyCodeOf = 111
    Case &HFFB0& To &HFFB9&: KeyCodeOf = Symbol - &HFFB0& + 96
    Case &HFFBE& To &HFFD5&: KeyCodeOf = Symbol - &HFFBE& + 112
    Case &HFFE1&, &HFFE2&: KeyCodeOf = 16
    Case &HFFE3&, &HFFE4&: KeyCodeOf = 17
    Case &HFFE5&: KeyCodeOf = 20
    Case &HFFE9&, &HFFEA&, &HFE03&: KeyCodeOf = 18
    Case &HFFEB&: KeyCodeOf = 91
    Case &HFFEC&: KeyCodeOf = 92
    Case &HFFFF&, &HFF9F&: KeyCodeOf = 46
    Case Else: KeyCodeOf = GtkSys.OtherKey(Symbol, Code)
    End Select
End Function

' A caption with & as GTK wants it, with _.
Public Function Underlined(ByVal Text As String) As String
    Dim i As Long, c As String
    If InStr(Text, "&") = 0 And InStr(Text, "_") = 0 Then Underlined = Text: Exit Function
    i = 1
    Do While i <= Len(Text)
        c = Mid$(Text, i, 1)
        If c = "_" Then
            c = "__"
        ElseIf c = "&" Then
            i = i + 1
            c = Mid$(Text, i, 1)
            If c <> "&" And c <> "" Then c = "_" & c
        End If
        Underlined = Underlined & c
        i = i + 1
    Loop
End Function

' GTK counts characters, a String has two units for some of them.
Public Function UnitsAt(ByRef Text As String, ByVal Characters As Long) As Long
    Dim n As Long
    Do While Characters > 0 And n < Len(Text)
        If IsPair(Text, n + 1) Then n = n + 1
        n = n + 1
        Characters = Characters - 1
    Loop
    UnitsAt = n
End Function

Public Function CharactersAt(ByRef Text As String, ByVal Units As Long) As Long
    Dim n As Long
    Do While n < Units And n < Len(Text)
        If IsPair(Text, n + 1) Then n = n + 1
        n = n + 1
        CharactersAt = CharactersAt + 1
    Loop
End Function

Private Function IsPair(ByRef Text As String, ByVal At As Long) As Boolean
    IsPair = (AscW(Mid$(Text, At, 1)) And &HFC00) = &HD800 And At < Len(Text)
End Function

' A color for a style sheet.
Public Function CssColor(ByVal Color As Long) As String
    Color = RealColor(Color)
    CssColor = "rgb(" & (Color And 255) & "," & ((Color \ 256) And 255) & "," & ((Color \ 65536) And 255) & ")"
End Function
