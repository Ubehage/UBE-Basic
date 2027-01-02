Attribute VB_Name = "GtkData"
' What the forms and controls that GTK draws share (compiler/DESIGN.md "Controls drawn by GTK"): the start of GTK, what it calls, and the lists.
Option Explicit

' What a signal of GTK means for the object that hears it (GtkVisual.Signal)
Public Enum GtkSignals
    sgClose = 1
    sgActive
    sgPlaces              ' (MakeArea) a widget that controls stand on
    sgCell                ' the same for the widget that a control is in
    sgPress               ' a mouse button: A which one, B how often; X and Y
    sgRelease
    sgMove
    sgEnter
    sgLeave
    sgWheel
    sgKeyDown             ' A the key's symbol, B its code, C the state of Shift, Ctrl and Alt
    sgKeyUp
    sgFormKey             ' the same, before a control of the form gets it
    sgFocus
    sgBlur
    sgMnemonic
    sgClicked
    sgChanged
    sgToggled
    sgSelected
    sgActivated
    sgScrolled
    sgBarSized
    sgOpened
    sgTimer
    sgSized               ' an area has another size: A its width, B its height
    sgDraw                ' what is drawn on it is to be shown (GtkPainter)
    sgMapped
    sgState               ' a button is pressed, or not any more
    sgPointer             ' GTK gave a text another pointer
    sgMenuOpens
    sgMenuCloses
    sgLeft                ' a form of the other set is the active one now
    sgMenusStale          ' GtkMenuBar.Ask
    sgReleased            ' a list: the release that waited for the choice
    sgKeysMoved           ' another widget of a form has the keys
    sgTyped               ' B: the characters that the input method has for a text (GtkVisual.WritesIn)
    sgComposes            ' the input method begins to put characters together: the keys are its own until the next one
    sgComposed
    sgGroup               ' the user's action on a text, of several changes
    sgGroupEnds
    sgPainted             ' GTK has drawn a frame (GtkStage)
    sgLooks               ' something looks different now: A GTK's picture of it
    sgInput               ' an event of GDK waits (GtkInput)
    sgSettings            ' the theme, the font or the size of texts is another one
End Enum

' Of the thread that asks: it has the forms that it loaded.
Public PerFormThread GtkForms As Collection     ' its loaded forms, in the order of loading
Public PerFormThread GtkActive As LongLong      ' the active form, an address, or 0
Public PerFormThread GtkLast As LongLong        ' the active form or the one that was it last, when no form of the other set was it later (Screen.ActiveForm)
Public PerFormThread GtkFocus As LongLong       ' the control with the focus, or 0
Public PerFormThread GtkModal As LongLong       ' the newest form shown modally, or 0
Private PerFormThread mFonts As String          ' GTK's own font: its name and its size in points
Private PerFormThread mSize As Double
Private PerFormThread mDots As Double           ' GtkDots, 0 when it is to be read
Private PerFormThread mDouble As Long           ' GtkDoubleTime and GtkDoubleFar, 0 when they are to be read
Private PerFormThread mFar As Long
Private PerFormThread mTyping As LongLong       ' puts characters together from dead keys, for KeyPress
Private PerFormThread mLeft As Long             ' what GtkLeft put off
Private PerFormThread mHeldFront As LongLong    ' the form that was active before a modal one of the other set

' Of all
Private mNameLock As LongLong
Private mNames As Long
Private mUsed() As Long                  ' the numbers of those that are free again
Private mUsedCount As Long
Private mHoldWas As LongLong             ' Runtime.OthersAtModal before GTK
Private mJoined As Long

' Of GTK's thread
Private mTurns As LongLong               ' counts how often a control got the focus
Private mCell As LongLong                ' the key under which a widget knows its object,
Private mPlace As LongLong               ' and the one under which it has its place (PlaceAt)
Private mSettings As Boolean             ' a setting of the desktop is another one now: OnSettings is on its way

' ---------------------------------------------------------------- the start

' Before the first thing of GTK on this thread.
Public Sub GtkReady()
    If Not GtkForms Is Nothing Then Exit Sub
    GtkStart
    Set GtkForms = New Collection
    If AtomicExchange(mJoined, 1) = 0 Then mHoldWas = OthersAtModal: OthersAtModal = AddressOf BoxHolds
End Sub

' On GTK's thread, once it runs: what all forms have.
Public Sub GtkPrepare()
    Dim css As LongLong, v(0 To 2) As LongLong
    mCell = g_strdup(U("ube-owner"))
    mPlace = g_strdup(U("ube-place"))
    v(0) = 20                                               ' G_TYPE_BOOLEAN: a TextBox keeps its selection when it gets the focus
    g_object_set_property gtk_settings_get_default(), U("gtk-entry-select-on-focus"), VarPtr(v(0))
    g_signal_connect_data gtk_settings_get_default(), U("notify"), AddressOf OnSetting, 0, 0, 0
    css = gtk_css_provider_new()
    ' the sizes that the program gives count, not the smallest ones of the theme
    gtk_css_provider_load_from_data css, U(".ube button, .ube entry, .ube checkbutton, .ube scrolledwindow, .ube scrollbar, .ube dropdown > button { min-height: 0; min-width: 0; } " & _
        ".ube button { padding: 0 4px; } .ube entry { padding: 0 6px; } .ube checkbutton { padding: 0; } .ube frame > label { margin: 0 6px; } " & _
        ".ube .ground { background-color: @theme_bg_color; } .ube .plain { border: none; box-shadow: none; outline: none; background: none; border-radius: 0; } " & _
        ".ube listview > row { padding: 1px 4px; min-height: 0; } .ube listview > row:selected { background-color: @theme_selected_bg_color; color: @theme_selected_fg_color; } .ube gridview > child { padding: 1px 4px; margin: 0; min-height: 0; border-radius: 0; } .ube gridview > child:selected { background-color: @theme_selected_bg_color; color: @theme_selected_fg_color; } .ubelist > contents { padding: 0; } .ube .ubebar { background: currentColor; min-width: 0; min-height: 0; } .ube .ubeframe { border: 1px solid currentColor; min-width: 0; min-height: 0; } .ube textview { padding: 2px 4px; } .ube .edged { border: 1px solid alpha(currentColor, 0.4); }"), -1
    gtk_style_context_add_provider_for_display gdk_display_get_default(), css, 600
End Sub

' GTK's own font.
Public Sub GtkFont(ByRef Name As String, ByRef Points As Double)
    Dim v(0 To 2) As LongLong, i As Long, s As String
    If mFonts = "" Then
        GtkReady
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

' Each thread that has forms is told once: the record is for one of them.
Private Function OnSettings(ByVal Data As LongPtr) As Long
    Dim list As LongLong, at As LongLong, form As LongLong, home As LongLong, done() As LongLong, n As Long, i As Long, r As LongLong
    mSettings = False
    ReDim done(0 To 7)
    list = gtk_window_get_toplevels()
    Do
        at = g_list_model_get_item(list, n + i)
        If at = 0 Then Exit Do
        form = FormOfRoot(at, home)
        g_object_unref at
        For at = 0 To n - 1
            If done(at) = home Then form = 0
        Next
        If form <> 0 Then
            If n > UBound(done) Then ReDim Preserve done(0 To 2 * n)
            done(n) = home
            n = n + 1
            r = NewRecord(form, sgSettings)
            If r <> 0 Then PutRecord home, r
        Else
            i = i + 1
        End If
    Loop
End Function

Private Sub SettingsCame()
    Dim f As GtkForm, was As Double
    was = GtkDots()
    mDots = 0: mFonts = "": mDouble = 0
    For Each f In GtkForms
        f.Restyle GtkDots() <> was
    Next
End Sub

' Two presses are a double click when no more time lies between them, in milliseconds, and no more units.
Public Function GtkDoubleTime() As Long
    If mDouble = 0 Then mDouble = NumberSet("gtk-double-click-time"): mFar = NumberSet("gtk-double-click-distance")
    GtkDoubleTime = mDouble
End Function

Public Function GtkDoubleFar() As Long
    GtkDoubleFar = IIf(mFar < 1, 5, mFar)
End Function

Private Function NumberSet(ByRef Name As String) As Long
    Dim v(0 To 2) As LongLong
    v(0) = 24                                                ' G_TYPE_INT
    g_object_get_property gtk_settings_get_default(), U(Name), VarPtr(v(0))
    NumberSet = MemLong(VarPtr(v(1)))
End Function

' ---------------------------------------------------------------- places. GTK counts in units: one is GDK's scale of a window in the screen's own pixels, and an inch has
' as many of them as GTK's texts are made for. The size of texts that the user chose is in that number, not in the scale. So a form is as large as its texts need it,
' whatever the two are, and also after a change; the size in twips stays.

Public Function GtkDots() As Double
    Dim d As Double                                          ' (set once: other threads read it too)
    If mDots = 0 Then
        d = NumberSet("gtk-xft-dpi") / 1024
        If d <= 0 Then d = 96                        ' (as GTK does when it has none)
        mDots = d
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
    SysLockEnter mNameLock
    If mUsedCount > 0 Then
        mUsedCount = mUsedCount - 1
        NewName = "ube" & mUsed(mUsedCount)
    Else
        mNames = mNames + 1
        NewName = "ube" & mNames
    End If
    SysLockLeave mNameLock
End Function

Public Sub DropName(ByRef Name As String)
    SysLockEnter mNameLock
    If mUsedCount = 0 Then ReDim mUsed(0 To 15)
    If mUsedCount > UBound(mUsed) Then ReDim Preserve mUsed(0 To mUsedCount * 2)
    mUsed(mUsedCount) = Mid$(Name, 4)
    mUsedCount = mUsedCount + 1
    SysLockLeave mNameLock
End Sub

' ---------------------------------------------------------------- what GTK calls

' Signal of Widget means What for Owner, on the thread that says so here. Kind: 0 (widget), 1 (widget, parameter), 2 (widget), which is held until it was told,
' 3 (controller, x, y), counted from the corner of the widget From, 4 (widget, a text), 5 (selection, first item, how many), 6 (widget) and 8 (widget, parameter): the
' answer to GTK is 1, 7 a menu or list opens: it is clear until the owner says that it may be seen; A is that, C whether GDK kept the press before it to itself.
Public Sub Listen(ByVal Widget As LongLong, ByRef Signal As String, ByVal Owner As LongLong, ByVal What As GtkSignals, Optional ByVal Kind As Long, _
    Optional ByVal From As LongLong)
    Dim p As LongLong, h As LongLong
    ' (GTK gives back one address: a block that says whom, what and which queue, freed with the connection)
    p = SysAlloc(40)
    If p = 0 Then RaiseNumber 7
    MemLongLong(p) = Owner
    MemLongLong(p + 8) = What
    MemLongLong(p + 16) = GtkHome()
    MemLongLong(p + 24) = Kind
    MemLongLong(p + 32) = From
    Select Case Kind
    Case 0, 2, 6, 7: h = AddressOf OnPlain
    Case 1, 4, 8, 9: h = AddressOf OnOther
    Case 3: h = AddressOf OnPlace
    Case 5: h = AddressOf OnRange
    End Select
    h = g_signal_connect_data(Widget, U(Signal), h, p, AddressOf OnGone, 0)
End Sub

Private Sub OnGone(ByVal Data As LongPtr, ByVal Closure As LongPtr)
    SysFree Data
End Sub

' On GTK's thread.
Private Sub Tell(ByVal Data As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double)
    Dim r As LongLong, what As Long
    what = MemLongLong(Data + 8)
    r = NewRecord(MemLongLong(Data), what)
    If r = 0 Then Exit Sub
    MemLongLong(r + RQ_A) = A: MemLongLong(r + RQ_B) = B: MemLongLong(r + RQ_C) = C
    DoubleAt(r + RQ_X) = X: DoubleAt(r + RQ_Y) = Y
    If what = sgFocus Then mTurns = mTurns + 1: MemLongLong(r + RQ_C) = mTurns
    Select Case MemLongLong(Data + 24)
    Case 2, 7: MemLongLong(r + RQ_HELD) = g_object_ref(A)
    Case 4: TextOfRecord r, B
    End Select
    If what = sgMove Or what = sgScrolled Or what = sgBarSized Or what = sgLooks Or what = sgPainted Then MemLong(r + RQ_FLAGS) = RF_LATEST
    TellHome MemLongLong(Data + 16), r
End Sub

Private Sub TextOfRecord(ByVal R As LongLong, ByVal Text As LongLong)
    Dim n As Long, p As LongLong
    Do While MemByte(Text + n) <> 0: n = n + 1: Loop
    p = SysAlloc(n + 1)
    If p = 0 Then Exit Sub
    MemCopy p, Text, n + 1
    MemLongLong(R + RQ_TEXT) = p
    MemLongLong(R + RQ_B) = p
End Sub

Private Function OnPlain(ByVal Widget As LongPtr, ByVal Data As LongPtr) As Long
    Dim c As Long
    If MemLongLong(Data + 24) = 7 Then
        gtk_widget_set_opacity Widget, 0
        If GtkPressKept Then c = 1
    End If
    Tell Data, Widget, 0, c, 0, 0
    If MemLongLong(Data + 24) = 6 Then OnPlain = 1
End Function

Private Function OnOther(ByVal Widget As LongPtr, ByVal A As LongPtr, ByVal Data As LongPtr) As Long
    If MemLongLong(Data + 24) = 9 Then If gtk_event_controller_focus_is_focus(Widget) = 0 Then Exit Function
    Tell Data, Widget, A, 0, 0, 0
    If MemLongLong(Data + 24) = 8 Then OnOther = 1
End Function

Private Function OnPlace(ByVal Controller As LongPtr, ByVal X As Double, ByVal Y As Double, ByVal Data As LongPtr) As Long
    Dim k As Long
    If MemLongLong(Data + 32) <> 0 Then k = gtk_widget_translate_coordinates(gtk_event_controller_get_widget(Controller), MemLongLong(Data + 32), X, Y, VarPtr(X), VarPtr(Y))
    Tell Data, 0, 0, gtk_event_controller_get_current_event_state(Controller), X, Y
End Function

Private Sub OnRange(ByVal Model As LongPtr, ByVal First As Long, ByVal Count As Long, ByVal Data As LongPtr)
    Tell Data, First, Count, 0, 0, 0
End Sub

' ---- on the form's thread

' Record R is done: for the object that it names, if that still has its widget.
Public Sub GtkTold(ByVal R As LongLong)
    Dim v As GtkVisual, f As GtkForm, what As Long, was As LongLong, used(0 To USE_TOP) As LongLong
    what = MemLongLong(R + RQ_WHAT)
    Set v = GtkAt(MemLongLong(R + RQ_OWNER))
    If v Is Nothing Then Exit Sub
    If v.Widget = 0 Then Exit Sub                           ' (it goes)
    If ProjectCarried Then
        ' (the form stays this thread's until the event is over, also when it is unloaded in it)
        Set f = v.FormOf()
        If Not f Is Nothing Then UseForm VarPtr(used(0)), ObjPtr(f)
        was = CarryTurn
        CarryTurn = 0
        ToldTo v, what, R
        CarryTurn = was
        If Not f Is Nothing Then FormUsed VarPtr(used(0))
    Else
        ToldTo v, what, R
    End If
End Sub

Private Sub ToldTo(ByVal V As GtkVisual, ByVal What As Long, ByVal R As LongLong)
    Dim f As GtkForm, k As Long
    If What = sgInput Then
        Set f = V
        TakeInput f, R
    ElseIf What = sgSettings Then
        SettingsCame
    Else
        If What = sgMove And GtkOwnMoves Then Exit Sub
        k = V.Signal(What, MemLongLong(R + RQ_A), MemLongLong(R + RQ_B), MemLongLong(R + RQ_C), DoubleAt(R + RQ_X), DoubleAt(R + RQ_Y))
    End If
End Sub

' ---- texts that the user writes

' MaxLength of a GtkTextBuffer (GtkEntry has one of its own): only what there is room for goes into it, also of what is pasted; a line end counts two.
Public Sub TextLimit(ByVal Buffer As LongLong, ByVal Most As Long)
    g_object_set_data Buffer, U("ube-most"), Most
End Sub

Public Sub TextLimits(ByVal Buffer As LongLong)
    GtkRun AddressOf Limits, Buffer
End Sub

Private Function Limits(ByVal Buffer As LongPtr) As Long
    g_signal_connect_data Buffer, U("insert-text"), AddressOf OnInsert, 0, 0, 0
End Function

Private Sub OnInsert(ByVal Buffer As LongPtr, ByVal Iter As LongPtr, ByVal Text As LongPtr, ByVal Count As Long, ByVal Data As LongPtr)
    Dim most As LongLong, a(0 To 9) As LongLong, b(0 To 9) As LongLong, p As LongLong, i As Long, n As Long, c As Long, units As Long
    most = g_object_get_data(Buffer, U("ube-most"))
    If most = 0 Then Exit Sub
    gtk_text_buffer_get_bounds Buffer, VarPtr(a(0)), VarPtr(b(0))
    p = gtk_text_buffer_get_text(Buffer, VarPtr(a(0)), VarPtr(b(0)), 1)
    Do While MemByte(p + i) <> 0: most = most - UnitsOfByte(MemByte(p + i)): i = i + 1: Loop
    g_free p
    p = g_malloc(CLngLng(Count) + 1)
    For i = 0 To Count - 1
        c = MemByte(Text + i)
        If c = 13 And i < Count - 1 Then If MemByte(Text + i + 1) = 10 Then c = -1
        If c >= 0 Then
            units = UnitsOfByte(c)
            If units > most Then Exit For
            most = most - units
            MemByte(p + n) = c
            n = n + 1
        End If
    Next
    If i < Count Then
        g_signal_stop_emission_by_name Buffer, U("insert-text")
        If n > 0 Then gtk_text_buffer_insert Buffer, Iter, p, n
    End If
    g_free p
End Sub

' How many units of a String the character has that begins with this byte of UTF-8; 0: it is not the first one.
Private Function UnitsOfByte(ByVal B As Long) As Long
    If B < 128 Then
        UnitsOfByte = IIf(B = 10, 2, 1)
    ElseIf B >= 240 Then
        UnitsOfByte = 2
    ElseIf B >= 192 Then
        UnitsOfByte = 1
    End If
End Function

' All of its text, with LF.
Public Function TextOfBuffer(ByVal Buffer As LongLong) As String
    Dim b(0 To 1) As LongLong
    b(0) = Buffer
    GtkRun AddressOf ReadsBuffer, VarPtr(b(0))
    TextOfBuffer = GtkText(b(1))
    g_free b(1)
End Function

Private Function ReadsBuffer(ByVal Block As LongPtr) As Long
    Dim a(0 To 9) As LongLong, b(0 To 9) As LongLong
    gtk_text_buffer_get_bounds MemLongLong(Block), VarPtr(a(0)), VarPtr(b(0))
    MemLongLong(Block + 8) = gtk_text_buffer_get_text(MemLongLong(Block), VarPtr(a(0)), VarPtr(b(0)), 1)
End Function


' Where the input method of the text in Inner puts its characters. GTK's own handler for them, Id, hears nothing from now on but what GtkVisual.TakeText gives it.
Public Function WriterOf(ByVal Inner As LongLong, ByRef Id As LongLong) As LongLong
    Dim b(0 To 2) As LongLong
    b(0) = Inner
    GtkRun AddressOf FindsWriter, VarPtr(b(0))
    Id = b(2)
    If Id <> 0 Then WriterOf = b(1): Exit Function
    g_return_if_fail_warning U("UBE"), U("GtkData.WriterOf"), U("the text has a handler for GtkIMContext::commit")
End Function

Private Function FindsWriter(ByVal B As LongPtr) As Long
    Dim list As LongLong, c As LongLong, w As LongLong, i As Long, inner As LongLong
    inner = MemLongLong(B)
    list = gtk_widget_observe_controllers(inner)
    Do While i < g_list_model_get_n_items(list) And w = 0
        c = g_list_model_get_item(list, i)
        If g_type_check_instance_is_a(c, gtk_event_controller_key_get_type()) <> 0 Then w = gtk_event_controller_key_get_im_context(c)
        g_object_unref c
        i = i + 1
    Loop
    g_object_unref list
    If w = 0 Then Exit Function
    MemLongLong(B + 8) = w
    MemLongLong(B + 16) = g_signal_handler_find(w, 17, g_signal_lookup(U("commit"), gtk_im_context_get_type()), 0, 0, 0, inner)       ' (the one with the text as its data)
    If MemLongLong(B + 16) <> 0 Then g_signal_handler_block w, MemLongLong(B + 16)
End Function

' The writer B, its blocked handler and a text: GTK writes that as if the user had typed it.
Public Function Commits(ByVal B As LongPtr) As Long
    g_signal_handler_unblock MemLongLong(B), MemLongLong(B + 8)
    g_signal_emit_by_name MemLongLong(B), U("commit"), MemLongLong(B + 16), 0
    g_signal_handler_block MemLongLong(B), MemLongLong(B + 8)
End Function

' The characters that the key of this signal gives, for what has no input method; none for a dead key, and with the next key both come as one. Written: the widget is
' a text, whose characters come from its input method: only those of the keys that write nothing. To be asked before the program's code runs: the event is gone after it.
Public Function TypedText(ByVal Symbol As Long, ByVal State As Long, ByVal Written As Boolean) As String
    Dim ch As Long, ctrl As Boolean, b(0 To 3) As LongLong
    ctrl = (State And 4) <> 0 And (State And &H2000&) = 0
    If Not ctrl And Not Written And GtkKeyEvent <> 0 Then
        If mTyping = 0 Then mTyping = gtk_im_context_simple_new(): GtkRun AddressOf HearsTyping, mTyping
        b(0) = mTyping: b(1) = GtkKeyEvent
        GtkRun AddressOf Filters, VarPtr(b(0))
        If b(3) <> 0 Then TypedText = GtkText(b(3)): g_free b(3)
        If b(2) <> 0 Then Exit Function
        TypedText = ""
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

Private Function HearsTyping(ByVal Context As LongPtr) As Long
    g_signal_connect_data Context, U("commit"), AddressOf OnTyped, 0, 0, 0
End Function

Private Function Filters(ByVal B As LongPtr) As Long
    g_object_set_data MemLongLong(B), U("ube-typed"), 0
    MemLongLong(B + 16) = gtk_im_context_filter_keypress(MemLongLong(B), MemLongLong(B + 8))
    MemLongLong(B + 24) = g_object_get_data(MemLongLong(B), U("ube-typed"))
    g_object_set_data MemLongLong(B), U("ube-typed"), 0
End Function

Private Sub OnTyped(ByVal Context As LongPtr, ByVal Text As LongPtr, ByVal Data As LongPtr)
    Dim was As LongLong
    was = g_object_get_data(Context, U("ube-typed"))
    g_object_set_data Context, U("ube-typed"), g_strdup(U(GtkText(was) & GtkText(Text)))
    If was <> 0 Then g_free was
End Sub

' A dead key before this counts no more.
Public Sub ForgetTyping()
    If mTyping <> 0 Then gtk_im_context_reset mTyping
End Sub

' A form of the other set has the focus now. The GtkForm that was the active one hears it in the loop, as those hear theirs.
Public Sub GtkLeft()
    GtkLast = 0
    If GtkActive <> 0 And mLeft = 0 Then mLeft = TimeStart(GtkActive, 0, sgLeft)
End Sub

Public Sub LeftFree()
    mLeft = 0
End Sub

' The form at Address goes.
Public Sub LeftEnds(ByVal Address As LongLong)
    If mLeft = 0 Or GtkActive <> Address Then Exit Sub
    TimeEnds mLeft
    mLeft = 0
End Sub

' ---- widgets that hold others at the places that the program gives them. The places stand at the widgets, for GTK's thread, which lays them out by itself.

' Makes Widget one of Owner's. What: sgPlaces: for controls, sgCell: the cell of a control. Tells: Owner hears of each new size (sgSized).
Public Sub MakeArea(ByVal Widget As LongLong, ByVal Owner As LongLong, ByVal What As GtkSignals, Optional ByVal Tells As Boolean)
    Dim b(0 To 3) As LongLong
    b(0) = Widget
    b(1) = Owner + What                                      ' (addresses of objects are multiples of 8)
    If Tells Then b(2) = GtkHome()
    b(3) = Owner
    GtkRun AddressOf MakesArea, VarPtr(b(0))
End Sub

Private Function MakesArea(ByVal B As LongPtr) As Long
    Dim w As LongLong, p As LongLong
    w = MemLongLong(B)
    g_object_set_data w, mCell, MemLongLong(B + 8)
    If MemLongLong(B + 16) <> 0 Then
        p = g_malloc(24)
        MemLongLong(p) = MemLongLong(B + 24): MemLongLong(p + 8) = MemLongLong(B + 16): MemLongLong(p + 16) = -1
        g_object_set_data_full w, U("ube-tells"), p, AddressOf FreesPlace
    End If
    gtk_widget_set_overflow w, 1                             ' GTK_OVERFLOW_HIDDEN
    gtk_widget_set_layout_manager w, gtk_custom_layout_new(0, AddressOf OnMeasure, AddressOf OnAllocate)
End Function

' The object of an area, and that area, for one of the widgets that it is made of: what MakeArea was told. (On GTK's thread.)
Public Function AreaAround(ByVal Widget As LongLong, ByRef Area As LongLong) As LongLong
    Do While Widget <> 0
        AreaAround = g_object_get_data(Widget, mCell)
        If AreaAround <> 0 Then Area = Widget: Exit Function
        Widget = gtk_widget_get_parent(Widget)
    Loop
    Area = 0
End Function

' ---- the order of what stands in an area, from below: its floor, if it has one, those without the focus (GtkControl.IsLight), the rail, the others

Public Function RailOf(ByVal Area As LongLong) As LongLong
    Dim b(0 To 1) As LongLong
    b(0) = Area
    GtkRun AddressOf FindsRail, VarPtr(b(0))
    RailOf = b(1)
End Function

Private Function FindsRail(ByVal B As LongPtr) As Long
    Dim r As LongLong
    r = g_object_get_data(MemLongLong(B), U("ube-rail"))
    If r = 0 Then
        r = gtk_box_new(0, 0)
        gtk_widget_set_visible r, 0
        gtk_box_append MemLongLong(B), r
        g_object_set_data MemLongLong(B), U("ube-rail"), r
    End If
    MemLongLong(B + 8) = r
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
    Dim w As LongLong, p As LongLong, fills As Boolean
    fills = (g_object_get_data(Widget, mCell) And 7) = sgCell
    w = gtk_widget_get_first_child(Widget)
    Do While w <> 0
        If gtk_widget_get_visible(w) <> 0 Then
            p = g_object_get_data(w, mPlace)
            If p = 0 Then
                If fills Then PutAt w, 0, 0, Wide, High
            ElseIf MemLong(p + 8) < 0 Then
                PutAt w, 0, 0, Wide, High
            ElseIf MemLong(p + 16) <> 0 Then
                PutAt w, MemLong(p), MemLong(p + 4), MemLong(p + 8), MemLong(p + 12)
            Else
                PutExact w, p
            End If
        End If
        w = gtk_widget_get_next_sibling(w)
    Loop
    p = g_object_get_data(Widget, U("ube-tells"))
    If p <> 0 Then If MemLong(p + 16) <> Wide Or MemLong(p + 20) <> High Then TellSize p, Wide, High
End Sub

Private Sub TellSize(ByVal P As LongLong, ByVal Wide As Long, ByVal High As Long)
    Dim r As LongLong
    r = NewRecord(MemLongLong(P), sgSized)
    If r = 0 Then Exit Sub
    MemLong(P + 16) = Wide: MemLong(P + 20) = High
    MemLongLong(r + RQ_A) = Wide: MemLongLong(r + RQ_B) = High
    MemLong(r + RQ_FLAGS) = RF_LATEST
    PutRecord MemLongLong(P + 8), r
End Sub

' Widget gets this place in its area at the next layout, which is asked for. Least: no less than it can be drawn in. W -1: all of the area.
Public Sub PlaceAt(ByVal Widget As LongLong, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, Optional ByVal Least As Boolean)
    Dim b(0 To 6) As LongLong
    b(1) = Widget: b(2) = X: b(3) = Y: b(4) = W: b(5) = H: b(6) = -CLng(Least)
    GtkCross AddressOf PutsPlace, VarPtr(b(0)), 6, 1
End Sub

Private Function PutsPlace(ByVal B As LongPtr) As Long
    Dim w As LongLong, p As LongLong, i As Long, other As Boolean
    w = MemLongLong(B + 8)
    p = g_object_get_data(w, mPlace)
    If p = 0 Then
        p = g_malloc(20)
        g_object_set_data_full w, mPlace, p, AddressOf FreesPlace
        other = True
    End If
    For i = 0 To 4
        If MemLong(p + 4 * i) <> MemLongLong(B + 16 + 8 * i) Then other = True: MemLong(p + 4 * i) = MemLongLong(B + 16 + 8 * i)
    Next
    If Not other Then Exit Function
    gtk_widget_queue_allocate w
    w = gtk_widget_get_parent(w)
    If w <> 0 Then gtk_widget_queue_allocate w
End Function

Private Sub FreesPlace(ByVal P As LongPtr)
    g_free P
End Sub

Private Sub PutExact(ByVal Widget As LongLong, ByVal At As LongLong)
    Dim n As Long
    gtk_widget_measure Widget, 0, -1, VarPtr(n), 0, 0, 0          ' (GTK wants to be asked before each time)
    gtk_widget_size_allocate Widget, At, -1
End Sub

' Widget gets a place in its area; no less than it can be drawn in.
Private Sub PutAt(ByVal Widget As LongLong, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
    Dim a(0 To 3) As Long, n As Long
    gtk_widget_measure Widget, 0, -1, VarPtr(n), 0, 0, 0
    If W < n Then W = n
    gtk_widget_measure Widget, 1, W, VarPtr(n), 0, 0, 0
    If H < n Then H = n
    a(0) = X: a(1) = Y: a(2) = W: a(3) = H
    gtk_widget_size_allocate Widget, VarPtr(a(0)), -1
End Sub

' ---------------------------------------------------------------- modal forms

' A modal form of the other set is about to be shown on this thread (A = 1) or has gone (2): Runtime.OthersAtModal. On Linux also a box.
Private Function BoxHolds(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim f As GtkForm
    If mHoldWas <> 0 Then ObjDefault mHoldWas, A, B
    If GtkForms Is Nothing Then Exit Function
    If A = 1 Then
        Set f = FrontForm()
        If Not f Is Nothing Then GtkSys.BoxOver f.Handle
        mHeldFront = GtkActive
    End If
    For Each f In GtkForms: f.Hold A = 1: Next
    If A <> 1 And mHeldFront <> 0 Then BackTo mHeldFront: mHeldFront = 0
End Function

' The form at Address was the active one before: it is again, when it is still there.
Private Sub BackTo(ByVal Address As LongLong)
    Dim f As GtkForm
    For Each f In GtkForms
        If ObjPtr(f) = Address Then If f.CanBeUsed Then f.ComeForward: Exit Sub
    Next
End Sub

' On Windows a box of this thread is about to be shown over its window Owner, 0 for none; gives the one that it gets. All GtkForms of the thread wait; the box itself
' disables its owner, and lets it be used again before it goes: so that is the active window then.
Public Function GtkBoxBegins(ByVal Owner As LongLong) As LongLong
    Dim f As GtkForm, o As GtkForm
    GtkBoxBegins = Owner
    If GtkForms Is Nothing Then Exit Function
    If Owner = 0 Then
        Set o = FrontForm()
        If Not o Is Nothing Then If o.CanBeUsed Then GtkBoxBegins = o.Handle Else Set o = Nothing
    End If
    For Each f In GtkForms: f.Hold True, f Is o: Next
End Function

Public Sub GtkBoxEnds()
    Dim f As GtkForm
    If GtkForms Is Nothing Then Exit Sub
    For Each f In GtkForms: f.Hold False: Next
End Sub

' The other forms of this thread wait for a modal one that GTK draws: those that do, for FormsGo.
Public Function FormsWait() As Collection
    Dim f As Form
    Set FormsWait = New Collection
    If Loaded Is Nothing Then Exit Function
    For Each f In Loaded
        FormsWait.Put f
        f.GtkHold True
    Next
End Function

Public Sub FormsGo(ByVal Which As Collection)
    Dim f As Form
    For Each f In Which
        If f.IsLoaded Then f.GtkHold False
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

' The character at a place as KeyAscii has it (AscW counts up to 65535).
Public Function KeyAsciiAt(ByRef Text As String, ByVal At As Long) As Integer
    Dim c As Long
    c = AscW(Mid$(Text, At, 1))
    KeyAsciiAt = IIf(c > 32767, c - 65536, c)
End Function

Private Function IsPair(ByRef Text As String, ByVal At As Long) As Boolean
    IsPair = (AscW(Mid$(Text, At, 1)) And &HFC00&) = &HD800& And At < Len(Text)
End Function

' A color for a style sheet.
Public Function CssColor(ByVal Color As Long) As String
    Color = RealColor(Color)
    CssColor = "rgb(" & (Color And 255) & "," & ((Color \ 256) And 255) & "," & ((Color \ 65536) And 255) & ")"
End Function
