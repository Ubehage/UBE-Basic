Attribute VB_Name = "GtkInput"
' What the user does to the forms that GTK draws (compiler/DESIGN.md "GTK has a thread of its own"). GDK's events do not go to GTK at once: each waits in the queue of
' the thread that has the form. That takes it (TakeInput), raises what comes before GTK's own doing, and then lets GTK have it or not. So the form of a busy thread
' keeps what it gets, in its order, and GTK's thread waits for nobody.
Option Explicit

' The block of ReadEvent: the event, its surface's window, the widget that has the mouse (0: what is below it); then what is found
Private Const EV_EVENT As Long = 0
Private Const EV_WINDOW As Long = 8       ' the GtkWindow of the form
Private Const EV_HOLDER As Long = 16
Private Const EV_TYPE As Long = 24
Private Const EV_BUTTON As Long = 32
Private Const EV_STATE As Long = 40
Private Const EV_SYMBOL As Long = 48
Private Const EV_CODE As Long = 56
Private Const EV_TIME As Long = 64
Private Const EV_X As Long = 72           ' Doubles: the place in EV_HOLDER, or in the area below the mouse
Private Const EV_Y As Long = 80
Private Const EV_OWNER As Long = 88       ' the object of that area and what it is (GtkData.MakeArea)
Private Const EV_INSIDE As Long = 96      ' 1: it is for a menu or a list that is open
Private Const EV_TURNX As Long = 104      ' the wheel
Private Const EV_TURNY As Long = 112
Private Const EV_KEYS As Long = 120       ' the object that has the keys
Private Const EV_AREA As Long = 128
Private Const EV_TAKEN As Long = 136      ' GiveEvent: GTK used it
Private Const EV_KEPT As Long = 144       ' mPressKept when it came
Private Const EV_WINDOWS As Long = 152    ' 1: a key that the window gets, though it came to a list (GtkToWindow)
Private Const EV_WORDS As Long = 19

' What GTK's thread knows
Private mGiven As LongLong                ' the event that GTK gets at this moment
Private mPressHeard As Boolean            ' a press came since a button went up last
Private mPressKept As Boolean             ' the button of the last event went down without a word to GTK: GDK keeps the press that closes a menu to itself
Private mKeptAt As LongLong               ' when that was so last, 0: a press came since
Private mNoHandler As Boolean             ' GTK's handler was not found: said once
Private mHooked As Boolean
Private mShut As LongLong
Private mForm As LongLong

' What a form's thread knows
Public PerFormThread GtkPressed As LongLong      ' where a mouse button went down that is still held
Private PerFormThread mPressGiven As Boolean     ' and GTK had that press
Private PerFormThread mPresses As Long           ' the buttons whose press GTK had: a bit for each
Private PerFormThread mLastTime As Long          ' the last press: when, where, which button, on what, and how many there were one after the other
Private PerFormThread mLastX As Double
Private PerFormThread mLastY As Double
Private PerFormThread mLastButton As Long
Private PerFormThread mLastOn As LongLong
Private PerFormThread mTimes As Long
Public PerFormThread GtkInputs As LongLong       ' how many presses and keys were taken so far
Public PerFormThread GtkAtePress As Boolean      ' the press that is answered now became a drag
Public PerFormThread GtkOwnMoves As Boolean      ' GTK gets a move of the mouse that the library has told already
Public PerFormThread GtkKeyEvent As LongLong     ' the event of the key that is answered now
Public PerFormThread GtkToWindow As Boolean      ' the key that is answered now closed the list that it was typed in: it is the window's now
Public PerFormThread GtkWithAlt As Boolean       ' GTK gets a key with Alt (not AltGr, which is Ctrl and Alt on Windows): it is no character, though GTK on Windows types it

' ---------------------------------------------------------------- GTK's thread

' Window has a surface: from the first one on the events of all are looked at.
Public Sub GtkCatch(ByVal Window As LongLong)
    GtkRun AddressOf Hooks, Window
End Sub

Private Function Hooks(ByVal Window As LongPtr) As Long
    Dim s As LongLong, id As LongLong
    s = gtk_native_get_surface(Window)
    If mHooked Or s = 0 Then Exit Function
    mHooked = True
    ' (the first two addresses of an object lead to its type)
    id = g_signal_add_emission_hook(g_signal_lookup(U("event"), MemLongLong(MemLongLong(s))), 0, AddressOf OnAnyEvent, 0, 0)
End Function

' Before GTK's handler of any surface hears an event: it is blocked while that has to wait.
Private Function OnAnyEvent(ByVal Hint As LongPtr, ByVal Count As Long, ByVal Values As LongPtr, ByVal Data As LongPtr) As Long
    Dim s As LongLong, e As LongLong, w As LongLong, id As LongLong, home As LongLong, form As LongLong, k As Long, shut As Boolean, r As LongLong
    OnAnyEvent = 1
    s = MemLongLong(Values + 8): e = MemLongLong(Values + 32)                ' (two values of 24 bytes, each with its type first)
    id = g_object_get_data(s, WordShut())
    If e <> mGiven Then
        k = gdk_event_get_event_type(e)
        If k = 2 Then mPressHeard = True: mKeptAt = 0                        ' GDK_BUTTON_PRESS
        If k >= 1 And k <= 7 Or k = 15 Then mPressKept = Not mPressHeard And (k = 3 Or (gdk_event_get_modifier_state(e) And &H1F00) <> 0)      ' (the others have no state)
        If mPressKept Then mKeptAt = g_get_monotonic_time()
        If k = 3 Then mPressHeard = False
        w = gtk_native_get_for_surface(s)
        If w = 0 Then Exit Function                                          ' (one of GDK's own, for a drag)
        form = HomeOf(w, home)
    End If
    If form <> 0 Then If Waits(k, home) Then shut = True
    If Not shut Then
        If id <> 0 Then g_object_set_data s, WordShut(), 0: If g_signal_handler_is_connected(s, id) <> 0 Then g_signal_handler_unblock s, id
        Exit Function
    End If
    shut = False
    If id <> 0 Then shut = g_signal_handler_is_connected(s, id) <> 0
    If Not shut Then
        id = g_signal_handler_find(s, 17, g_signal_lookup(U("event"), MemLongLong(MemLongLong(s))), 0, 0, 0, w)       ' (the one with the window as its data)
        If id = 0 Then
            If Not mNoHandler Then mNoHandler = True: g_return_if_fail_warning U("UBE"), U("GtkInput.OnAnyEvent"), U("the handler of GtkNative for GdkSurface::event is there")
            Exit Function
        End If
        g_signal_handler_block s, id
        g_object_set_data s, WordShut(), id
    End If
    r = NewRecord(form, sgInput)
    If r = 0 Then Exit Function
    MemLongLong(r + RQ_A) = gdk_event_ref(e)
    MemLongLong(r + RQ_B) = k
    MemLongLong(r + RQ_X) = IIf(mPressKept, 1, 0)
    MemLongLong(r + RQ_HELD) = g_object_ref(w)
    MemLong(r + RQ_FLAGS) = RF_EVENT
    If k = 1 Then MemLong(r + RQ_FLAGS) = RF_EVENT Or RF_LATEST                 ' GDK_MOTION_NOTIFY
    ' (a key that is held: one press waits, as in Windows)
    If k = 4 Then MemLongLong(r + RQ_C) = gdk_key_event_get_keyval(e): MemLong(r + RQ_FLAGS) = RF_EVENT Or RF_LATEST Or RF_SAME
    AddInput home
    PutRecord home, r
End Function

Private Function Waits(ByVal K As Long, ByVal Home As LongLong) As Boolean
    Select Case K
    Case 2, 3, 4, 5, 15, 17 To 20: Waits = True                               ' buttons, keys, the wheel, fingers
    Case 1, 6 To 10, 16: Waits = InputWaits(Home)                             ' moves, entering, leaving, the keyboard, a grab that ended: only behind others, and while a button is held
    End Select
End Function

' The form and the queue of its thread that the window or popover W belongs to; 0: it is none of the library's.
Private Function HomeOf(ByVal W As LongLong, ByRef Home As LongLong) As LongLong
    W = gtk_widget_get_root(W)
    If W <> 0 Then HomeOf = FormOfRoot(W, Home)
End Function

Public Function FormOfRoot(ByVal W As LongLong, ByRef Home As LongLong) As LongLong
    Dim p As LongLong
    p = g_object_get_data(W, WordForm())
    If p = 0 Then Exit Function
    Home = MemLongLong(p)
    FormOfRoot = MemLongLong(p + 8)
End Function

' Block: the window, its form and the queue of the form's thread.
Public Sub FormIs(ByVal Window As LongLong, ByVal Form As LongLong)
    Dim b(0 To 2) As LongLong
    b(0) = Window: b(1) = Form: b(2) = GtkHome()
    GtkRun AddressOf SetsForm, VarPtr(b(0))
End Sub

Private Function SetsForm(ByVal B As LongPtr) As Long
    Dim p As LongLong
    p = g_malloc(16)
    MemLongLong(p) = MemLongLong(B + 16)
    MemLongLong(p + 8) = MemLongLong(B + 8)
    g_object_set_data_full MemLongLong(B), WordForm(), p, AddressOf Frees
End Function

Private Sub Frees(ByVal P As LongPtr)
    g_free P
End Sub

' The window of B: no event of it waits for its thread any more.
Public Sub FormLeaves(ByVal Window As LongLong)
    g_object_set_data Window, WordForm(), 0
End Sub

' What the event is and where.
Private Function ReadEvent(ByVal B As LongPtr) As Long
    Dim e As LongLong, n As LongLong, w As LongLong, k As Long, x As Double, y As Double, a As Double, d As Double, p As LongLong, at As LongLong
    e = MemLongLong(B + EV_EVENT)
    k = gdk_event_get_event_type(e)
    MemLongLong(B + EV_TYPE) = k
    MemLongLong(B + EV_STATE) = gdk_event_get_modifier_state(e)
    MemLongLong(B + EV_TIME) = gdk_event_get_time(e)
    n = gtk_native_get_for_surface(gdk_event_get_surface(e))
    w = MemLongLong(B + EV_WINDOW)
    If n <> 0 And n <> w Then MemLongLong(B + EV_INSIDE) = 1
    If k = 2 Or k = 3 Then MemLongLong(B + EV_BUTTON) = gdk_button_event_get_button(e) Else If k >= 17 And k <= 20 Then MemLongLong(B + EV_BUTTON) = 1
    If k = 15 Then gdk_scroll_event_get_deltas e, B + EV_TURNX, B + EV_TURNY: TurnsOf e, B
    If k = 4 Or k = 5 Then
        MemLongLong(B + EV_SYMBOL) = gdk_key_event_get_keyval(e)
        MemLongLong(B + EV_CODE) = gdk_key_event_get_keycode(e)
        p = AreaAround(gtk_window_get_focus(w), at)
        MemLongLong(B + EV_KEYS) = p And -8
        Exit Function
    End If
    If n = 0 Then Exit Function
    If gdk_event_get_position(e, VarPtr(x), VarPtr(y)) = 0 Then Exit Function
    gtk_native_get_surface_transform n, VarPtr(a), VarPtr(d)
    x = x - a: y = y - d
    at = MemLongLong(B + EV_HOLDER)
    If at = 0 Then p = AreaAround(gtk_widget_pick(n, x, y, 0), at): MemLongLong(B + EV_OWNER) = p
    MemLongLong(B + EV_AREA) = at
    If at <> 0 Then k = gtk_widget_translate_coordinates(n, at, x, y, B + EV_X, B + EV_Y)
End Function

Private Sub TurnsOf(ByVal E As LongLong, ByVal B As LongLong)
    Dim x As Double, y As Double
    Select Case gdk_scroll_event_get_direction(E)
    Case 0: y = -1
    Case 1: y = 1
    Case 2: x = -1
    Case 3: x = 1
    Case Else: Exit Sub
    End Select
    DoubleAt(B + EV_TURNX) = x: DoubleAt(B + EV_TURNY) = y
End Sub

' GTK gets the event of Block now; EV_TAKEN: it used it.
Private Function GivesEvent(ByVal B As LongPtr) As Long
    Dim e As LongLong, s As LongLong, was As LongLong, k As Long
    e = MemLongLong(B + EV_EVENT)
    s = gdk_event_get_surface(e)
    k = gdk_event_get_event_type(e)
    If MemLongLong(B + EV_WINDOWS) <> 0 Then s = gtk_native_get_surface(MemLongLong(B + EV_WINDOW))
    If gdk_surface_get_mapped(s) = 0 And k <> 7 And k <> 16 Then Exit Function              ' GDK_LEAVE_NOTIFY, GDK_GRAB_BROKEN
    was = mGiven: mGiven = e
    mPressKept = MemLongLong(B + EV_KEPT) <> 0                                 ' (others came since)
    If mPressKept Then mKeptAt = g_get_monotonic_time() Else If k = 2 Then mKeptAt = 0
    k = 0
    g_signal_emit_by_name s, U("event"), e, VarPtr(k)
    mGiven = was
    MemLongLong(B + EV_TAKEN) = k
End Function

' For GtkMenuBar, on GTK's thread: a menu that opens now does so because of a press that GTK did not hear of. (GTK opens a menu in another one 80 ms after the mouse
' came to its item, and by then the button can be up and the mouse have told more.)
Public Property Get GtkPressKept() As Boolean
    GtkPressKept = mPressKept
    If mKeptAt <> 0 Then If g_get_monotonic_time() - mKeptAt < 250000 Then GtkPressKept = True
End Property

' The keys under which a surface and a window have what belongs to them.
Private Function WordShut() As LongLong
    If mShut = 0 Then mShut = g_strdup(U("ube-shut"))
    WordShut = mShut
End Function

Private Function WordForm() As LongLong
    If mForm = 0 Then mForm = g_strdup(U("ube-form"))
    WordForm = mForm
End Function

' ---------------------------------------------------------------- the form's thread

' A thing of the user's in form F: record R.
Public Sub TakeInput(ByVal F As GtkForm, ByVal R As LongLong)
    Dim b(0 To EV_WORDS) As LongLong, k As Long
    b(0) = MemLongLong(R + RQ_A)
    k = MemLongLong(R + RQ_B)
    b(EV_WINDOW \ 8) = F.Widget
    b(EV_KEPT \ 8) = MemLongLong(R + RQ_X)
    If GtkPressed <> 0 And k <> 2 And k <> 15 Then b(EV_HOLDER \ 8) = HolderOf(GtkAt(GtkPressed))
    Select Case k
    Case 2, 17: DoPress F, VarPtr(b(0))
    Case 3, 19, 20: DoRelease F, VarPtr(b(0))
    Case 1, 18: DoMove F, VarPtr(b(0))
    Case 4, 5: DoKey F, VarPtr(b(0)), k = 4
    Case 15: DoWheel F, VarPtr(b(0))
    Case Else: Gives VarPtr(b(0))
    End Select

End Sub

' The widget whose corner the places on V count from.
Private Function HolderOf(ByVal V As GtkVisual) As LongLong
    If V.Widget = 0 Then Exit Function
    If V.IsContainer Then HolderOf = V.Area Else HolderOf = V.Place
End Function

Private Sub Reads(ByVal B As LongLong)
    GtkRun AddressOf ReadEvent, B
End Sub

Private Sub Gives(ByVal B As LongLong)
    GtkRun AddressOf GivesEvent, B
End Sub

' The object below the mouse, and the place on it.
Private Function Below(ByVal B As LongLong, ByRef X As Double, ByRef Y As Double) As GtkVisual
    Dim p As LongLong, w As LongLong, k As Long
    X = DoubleAt(B + EV_X): Y = DoubleAt(B + EV_Y)
    p = MemLongLong(B + EV_OWNER) And -8
    If p = 0 Then Exit Function
    Set Below = GtkAt(p)
    If Below.Widget = 0 Then Set Below = Nothing: Exit Function
    ' (the edge or the caption of a frame: it is in the frame's cell, but not in its area)
    w = HolderOf(Below)
    If w <> 0 And w <> MemLongLong(B + EV_AREA) Then k = gtk_widget_translate_coordinates(MemLongLong(B + EV_AREA), w, X, Y, VarPtr(X), VarPtr(Y))
End Function

Private Sub DoPress(ByVal F As GtkForm, ByVal B As LongLong)
    Dim v As GtkVisual, x As Double, y As Double, button As Long, t As Long, form As LongLong
    Reads B
    GtkInputs = GtkInputs + 1
    button = MemLongLong(B + EV_BUTTON): t = MemLong(B + EV_TIME)
    mPresses = mPresses And Not BitOf(button)
    If F.IsHeld Then Exit Sub
    If MemLongLong(B + EV_INSIDE) <> 0 Then GivesPress B, button: Exit Sub
    Set v = Below(B, x, y)
    If v Is Nothing Then GtkPressed = 0: GivesPress B, button: Exit Sub                                              ' (the menu bar)
    If button = mLastButton And mLastOn = ObjPtr(v) And TicksBetween(mLastTime, t) <= GtkDoubleTime And Abs(x - mLastX) <= GtkDoubleFar And Abs(y - mLastY) <= GtkDoubleFar Then
        mTimes = mTimes + 1
    Else
        mTimes = 1
    End If
    mLastTime = t: mLastX = x: mLastY = y: mLastButton = button: mLastOn = ObjPtr(v)
    form = ObjPtr(F)
    ' (Validate of the control that has the focus may keep it there)
    mPressGiven = False
    If Not F.MayPress(v) Then GtkPressed = 0: Exit Sub
    If v.Widget = 0 Then Exit Sub
    GtkAtePress = False
    GtkPressed = ObjPtr(v)
    InputWatch True
    If v.Signal(sgPress, button, mTimes, MemLongLong(B + EV_STATE), x, y) <> 0 Or GtkAtePress Then GtkAtePress = False: Exit Sub
    ' (the program waited in its event, and the button went up in the meantime: GTK would hold it for ever)
    If GtkPressed = 0 Then Exit Sub
    mPressGiven = True
    GivesPress B, button
End Sub

Private Sub GivesPress(ByVal B As LongLong, ByVal Button As Long)
    mPresses = mPresses Or BitOf(Button)
    Gives B
End Sub

Private Function BitOf(ByVal Button As Long) As Long
    BitOf = 2 ^ (Button And 15)
End Function

Private Function TicksBetween(ByVal A As Long, ByVal B As Long) As LongLong
    TicksBetween = (CLngLng(B) - A) And &HFFFFFFFF^
End Function

' The object at Address, where the button may be held, has no widget any more.
Public Sub PressGone(ByVal Address As LongLong)
    If GtkPressed <> Address Then Exit Sub
    GtkPressed = 0
    InputWatch False
End Sub

' (A press after a drag is a first one.)
Public Sub ForgetPresses()
    mLastButton = 0
End Sub

Private Sub DoRelease(ByVal F As GtkForm, ByVal B As LongLong)
    Dim v As GtkVisual, given As Boolean, k As Long
    Reads B
    ' (GTK counts: no button goes up that did not go down. That of a press that closed a menu it has to hear of, see GtkPressKept)
    k = BitOf(MemLongLong(B + EV_BUTTON))
    given = (mPresses And k) <> 0
    mPresses = mPresses And Not k
    If GtkPressed = 0 Then
        If given Or MemLongLong(B + EV_KEPT) <> 0 And Not F.IsHeld Then Gives B
        Exit Sub
    End If
    Set v = GtkAt(GtkPressed)
    ' (another button went up than the first one that went down: the mouse stays with it)
    If (MemLongLong(B + EV_STATE) And &H700 And Not StateOf(MemLongLong(B + EV_BUTTON))) = 0 Then GtkPressed = 0: mPressGiven = False: InputWatch False
    k = v.Signal(sgRelease, MemLongLong(B + EV_BUTTON), 1, MemLongLong(B + EV_STATE), DoubleAt(B + EV_X), DoubleAt(B + EV_Y))
    If given Then Gives B
End Sub

Private Function StateOf(ByVal Button As Long) As Long
    If Button >= 1 And Button <= 3 Then StateOf = 128 * 2 ^ Button
End Function

Private Sub DoMove(ByVal F As GtkForm, ByVal B As LongLong)
    Dim v As GtkVisual, k As Long
    If GtkPressed <> 0 Then
        Set v = GtkAt(GtkPressed)
        If Not mPressGiven Or GtkDragging <> 0 Or v.HasPend Then
            Reads B
            k = v.Signal(sgMove, 0, 0, MemLongLong(B + EV_STATE), DoubleAt(B + EV_X), DoubleAt(B + EV_Y))
            GtkOwnMoves = True
            Gives B
            GtkOwnMoves = False
            Exit Sub
        End If
    End If
    Gives B
End Sub

Private Sub DoWheel(ByVal F As GtkForm, ByVal B As LongLong)
    Dim v As GtkVisual, x As Double, y As Double
    Reads B
    If F.IsHeld Then Exit Sub
    If MemLongLong(B + EV_INSIDE) = 0 Then Set v = Below(B, x, y)
    If Not v Is Nothing Then
        If v.Signal(sgWheel, 0, 0, MemLongLong(B + EV_STATE), DoubleAt(B + EV_TURNX), DoubleAt(B + EV_TURNY)) <> 0 Then Exit Sub
        Gives B
        ' (what a control does not use is for what it stands on)
        If MemLongLong(B + EV_TAKEN) <> 0 Then Exit Sub
        Do
            Set v = v.Around()
            If v Is Nothing Then Exit Do
            If v.Widget = 0 Then Exit Do
        Loop Until v.Signal(sgWheel, 0, 0, MemLongLong(B + EV_STATE), DoubleAt(B + EV_TURNX), DoubleAt(B + EV_TURNY)) <> 0
        Exit Sub
    End If
    Gives B
End Sub

Private Sub DoKey(ByVal F As GtkForm, ByVal B As LongLong, ByVal Down As Boolean)
    Dim v As GtkVisual, goes As Long, was As LongLong, p As LongLong
    Reads B
    If F.IsHeld Then Exit Sub
    p = MemLongLong(B + EV_KEYS)
    If p <> 0 And p <> ObjPtr(F) Then Set v = GtkAt(p)
    If Not Down Then
        If v Is Nothing Then
            goes = F.Signal(sgKeyUp, MemLongLong(B + EV_SYMBOL), MemLongLong(B + EV_CODE), MemLongLong(B + EV_STATE), 0, 0)
        Else
            goes = v.Signal(sgKeyUp, MemLongLong(B + EV_SYMBOL), MemLongLong(B + EV_CODE), MemLongLong(B + EV_STATE), 0, 0)
        End If
        Gives B
        Exit Sub
    End If
    GtkInputs = GtkInputs + 1
    was = GtkKeyEvent
    GtkToWindow = False
    GtkKeyEvent = MemLongLong(B + EV_EVENT)
    goes = F.Signal(sgFormKey, MemLongLong(B + EV_SYMBOL), MemLongLong(B + EV_CODE), MemLongLong(B + EV_STATE), 0, 0)
    If goes = 0 And Not v Is Nothing Then If v.Widget <> 0 Then goes = v.Signal(sgKeyDown, MemLongLong(B + EV_SYMBOL), MemLongLong(B + EV_CODE), MemLongLong(B + EV_STATE), 0, 0)
    GtkKeyEvent = was
    If goes <> 0 Then Exit Sub
    If GtkToWindow Then MemLongLong(B + EV_WINDOWS) = 1
    GtkWithAlt = (MemLongLong(B + EV_STATE) And 12) = 8                         ' GDK_CONTROL_MASK, GDK_ALT_MASK
    Gives B
    GtkWithAlt = False
End Sub
