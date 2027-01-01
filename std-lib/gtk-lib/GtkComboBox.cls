VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkComboBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "IntegralHeight Sorted Style"
' ComboBox. Style 2 is GTK's drop-down list; for the others GTK has nothing (any more): an entry with a button that opens the list (0), or with
' the list below it (1).
Option Explicit
Inherits GtkListBase
Shows DataSource DataField DataMember DataChanged DataFormat

Public Event Change()
Public Event DropDown()

Private mStyle As Long
Private mLocked As Boolean
Private mWords As String          ' the text, until there is a widget
Private mEntry As LongLong
Private mButton As LongLong       ' Style 0: GtkMenuButton, and the list that it opens
Private mList As LongLong
Private mQuiet As Boolean
Private mAltered As Boolean       ' GTK has written
Private mWhole As Boolean         ' IntegralHeight
Private mInner As LongLong        ' Style 2: GTK's list in it, known from the first time that it opens
Private mFirst As Long            ' the text that the user drags, in characters of GTK
Private mLast As Long
Private mWas As Long              ' and what was chosen when it opened

Friend Property Get BoundValue() As Variant
    BoundValue = Words()
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
    Dim i As Long
    If mStyle <> 2 Or Widget = 0 Then Text = TextOfField(NewValue): Exit Property
    i = FindItem(TextOfField(NewValue))
    If i <> Current() Then MakeCurrent i: RaiseClick
End Property

Friend Property Get ClickAlters() As Boolean
    ClickAlters = True
End Property

Friend Sub Reset()
    ResetList
    mStyle = 0: mLocked = False: mWords = "": mWhole = True
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkComboBox
    CopyList Other
    Set o = Other
    mStyle = o.Style: mLocked = o.Locked: mWhole = o.IntegralHeight
    If mStyle <> 2 Then mWords = o.Text
End Sub

Friend Sub StartSize()
    StartAs 1200, 420
End Sub

Friend Sub Build()
    Dim w As LongLong, p As LongLong
    If mStyle = 2 Then
        w = gtk_drop_down_new(MakeModel(), 0)
        PutWidget w, True
        Listen PartIn(w, gtk_popover_get_type()), "show", ObjPtr(Me), sgOpened, 7
        p = PartIn(w, gtk_label_get_type())
        If p <> 0 Then gtk_label_set_text p, U("")                  ' (GTK says "(None)" there as long as nothing is chosen)
        TakeFirst
        MakeCurrent -1
        Listen w, "notify::selected", ObjPtr(Me), sgSelected, 1
        Exit Sub
    End If
    mEntry = gtk_entry_new()
    gtk_editable_set_width_chars mEntry, 1
    gtk_widget_set_hexpand mEntry, 1
    mList = MakeView()
    If mStyle = 1 Then
        w = gtk_box_new(1, 0)
        gtk_box_append w, mEntry
        gtk_widget_set_vexpand mList, 1
        gtk_box_append w, mList
    Else
        w = gtk_box_new(0, 0)
        gtk_widget_add_css_class w, U("linked")
        gtk_box_append w, mEntry
        mButton = gtk_menu_button_new()
        p = gtk_popover_new()
        gtk_popover_set_has_arrow p, 0
        gtk_widget_set_halign p, 2                                  ' GTK_ALIGN_END: it ends where the button does
        gtk_popover_set_child p, mList
        gtk_scrolled_window_set_propagate_natural_height mList, 1
        gtk_scrolled_window_set_max_content_height mList, 240
        gtk_widget_set_focusable mButton, 0
        gtk_menu_button_set_popover mButton, p
        gtk_scrolled_window_set_has_frame mList, 0
        gtk_widget_add_css_class p, U("ube")
        gtk_widget_add_css_class p, U("ubelist")
        gtk_box_append w, mButton
        gtk_widget_set_size_request mList, UnitsOf(TwipsWidth), -1
        Listen p, "show", ObjPtr(Me), sgOpened, 7
    End If
    PutWidget w, True
    WritesIn InkWidget
    TakeFirst
    gtk_editable_set_text mEntry, U(mWords & "")
    mWords = ""
    PutLock
    FitRows
    Listen mEntry, "changed", ObjPtr(Me), sgChanged
End Sub

Friend Sub Ended()
    EndList
    mEntry = 0: mButton = 0: mList = 0: mInner = 0
End Sub

' ---- OLE drag and drop: the selected text

Friend Property Get OleKind() As Long
    OleKind = 3
End Property

Friend Property Get PicksAtPress() As Boolean
    PicksAtPress = mStyle = 1
End Property

Private Function OnSelection(ByVal X As Double, ByVal Y As Double) As Boolean
    Dim s As String, k As Long, a As Double, b As Double
    If mEntry = 0 Then Exit Function
    k = gtk_widget_translate_coordinates(Place, mEntry, X, Y, VarPtr(a), VarPtr(b))
    If a < 0 Or b < 0 Or a >= gtk_widget_get_width(mEntry) Or b >= gtk_widget_get_height(mEntry) Then Exit Function
    If gtk_editable_get_selection_bounds(mEntry, VarPtr(mFirst), VarPtr(mLast)) = 0 Then Exit Function
    s = Words()
    k = EntryAt(mEntry, Place, X, Y, CharactersAt(s, Len(s)), True)
    OnSelection = k >= mFirst And k < mLast
End Function

Friend Sub OleHeld(ByVal X As Double, ByVal Y As Double, ByRef Held As Variant, ByRef Effects As Long)
    Dim s As String, a As Long
    If GtkFocus <> ObjPtr(Me) Or Not OnSelection(X, Y) Then Exit Sub
    s = Words()
    a = UnitsAt(s, mFirst)
    Held = Mid$(s, a + 1, UnitsAt(s, mLast) - a)
    Effects = IIf(mLocked, 1, 3)
End Sub

Friend Sub OleClicked(ByVal X As Double, ByVal Y As Double)
    Dim s As String, k As Long
    s = Words()
    k = EntryAt(mEntry, Place, X, Y, CharactersAt(s, Len(s)), False)
    If GtkFocus <> ObjPtr(Me) Then TakeFocus
    gtk_editable_select_region mEntry, k, k
End Sub

Friend Sub OleTaken()
    mQuiet = True
    gtk_editable_delete_text mEntry, mFirst, mLast
    mQuiet = False
    Typed
End Sub

' (Only Style 1 has its list in it; the others are as high as an entry needs.)
Friend Property Get WholeRows() As Boolean
    WholeRows = mWhole And mStyle = 1
End Property

Friend Property Get AboveRows() As Long
    gtk_widget_measure mEntry, 1, -1, 0, VarPtr(AboveRows), 0, 0
End Property

Friend Property Get FocusWidget() As LongLong
    FocusWidget = IIf(mStyle = 2, Widget, mEntry)
End Property

' (The list that opens is as wide as it is.)
Friend Sub PlaceChanged()
    ListPlaced
    If mButton <> 0 Then gtk_widget_set_size_request mList, UnitsOf(TwipsWidth), -1
End Sub

Friend Function BackParts() As String
    BackParts = IIf(mStyle = 2, " > button", " entry")
End Function

Friend Property Get Writes() As Boolean
    Writes = mEntry <> 0 And Not mLocked
End Property

Friend Property Get InkWidget() As LongLong
    If mEntry <> 0 Then InkWidget = gtk_editable_get_delegate(mEntry)
End Property

Friend Sub Written()
    If mAltered Then mAltered = False: Typed
End Sub

' The user changed the text: one of one's own is no item.
Private Sub Typed()
    Hush True
    MakeCurrent -1
    Hush False
    Altered
    RaiseEvent Change
End Sub

Private Sub PutLock()
    If mEntry <> 0 Then gtk_editable_set_editable mEntry, IIf(mLocked, 0, 1)
End Sub

Private Function Words() As String
    If Widget = 0 Then
        Words = mWords
    ElseIf mEntry = 0 Then
        Words = ItemText(Current())
    Else
        Words = GtkText(gtk_editable_get_text(mEntry))
    End If
End Function

Private Sub PutWords(ByRef NewText As String)
    mQuiet = True
    gtk_editable_set_text mEntry, U(NewText & "")
    mQuiet = False
End Sub

' The user or the program chose an item: its text is the text.
Friend Sub Picked()
    If mEntry <> 0 And Current() >= 0 Then
        PutWords ItemText(Current())
        If GtkFocus = ObjPtr(Me) Then PickAll
    End If
    RaiseClick
End Sub

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Dim k As Long
    Select Case What
    Case sgOpened
        mWas = Current()
        If mStyle = 2 And mInner = 0 Then mInner = PartIn(Widget, gtk_list_view_get_type()): If mInner <> 0 Then Listen mInner, "activate", ObjPtr(Me), sgActivated, 1
        ' (the program may fill the list now: until then nothing is seen)
        RaiseEvent DropDown
        If Widget = 0 Then Exit Function
        If mStyle = 0 Then Reveal Current()
        gtk_widget_set_opacity A, 1
    Case sgFocus
        k = GtkFocus <> ObjPtr(Me)
        Signal = ControlSignal(What, A, B, C, X, Y)
        ' (as in VB6 all of its text is selected then; a TextBox keeps its selection)
        If k <> 0 And mEntry <> 0 And GtkFocus = ObjPtr(Me) Then PickAll
    Case sgActivated
        If B = mWas And B = Current() Then Picked                  ' (GTK is silent about an item that is chosen again)
    Case sgChanged
        If Giving Then mAltered = True Else If Not mQuiet Then Typed
    Case sgSelected
        If IsHushed Then Exit Function
        If mButton <> 0 Then gtk_menu_button_popdown mButton
        Picked
    Case sgKeyDown
        Signal = ControlSignal(What, A, B, C, X, Y)
        If Signal <> 0 Or Widget = 0 Or Composing Then Exit Function
        k = KeyCodeOf(A, B)
        If (k = 115 And ShiftIn(C) = 0) Or (k = 40 And ShiftIn(C) = 4) Then
            If mButton <> 0 Then gtk_menu_button_popup mButton Else If mStyle = 2 Then g_signal_emit_by_name Widget, U("activate"), 0, 0
            If mButton <> 0 Or mStyle = 2 Then Signal = 1
            Exit Function
        End If
        If mStyle = 2 Then
            If ListKey(k, ShiftIn(C), gdk_keyval_to_unicode(A)) Then Signal = 1
        ElseIf k = 38 Or k = 40 Or k = 33 Or k = 34 Then
            If StepBy(Choose(k - 32, -8, 8, 0, 0, 0, -1, 0, 1)) Then Signal = 1
        End If
    Case Else
        Signal = ListSignal(What, A, B, C, X, Y)
        If What <> sgPress Or A <> 1 Or (B And 1) = 0 Or Signal <> 0 Or Widget = 0 Or ShiftIn(C) <> 0 Then Exit Function
        If OnSelection(X, Y) Then OleClicked X, Y                    ' (as in a TextBox)
    End Select
End Function

' The first widget of this kind in W.
Private Function PartIn(ByVal W As LongLong, ByVal Kind As LongLong) As LongLong
    W = gtk_widget_get_first_child(W)
    Do While W <> 0 And PartIn = 0
        If g_type_check_instance_is_a(W, Kind) <> 0 Then PartIn = W Else PartIn = PartIn(W, Kind)
        W = gtk_widget_get_next_sibling(W)
    Loop
End Function

Private Function StepBy(ByVal Count As Long) As Boolean
    Dim n As Long
    StepBy = True
    If CountNow = 0 Then Exit Function
    n = Current() + Count
    If n < 0 Then n = 0
    If n >= CountNow Then n = CountNow - 1
    If n = Current() Then Exit Function
    MakeCurrent n
    Picked
End Function

' ---------------------------------------------------------------- the members

Public Property Get Text() As String
Attribute Text.VB_UserMemId = 0
    Ready
    Text = Words()
End Property

' With Style 2 only the text of an item.
Public Property Let Text(ByVal NewText As String)
    Dim i As Long
    Ready
    If Widget = 0 Then mWords = NewText: Exit Property
    If mEntry = 0 Then
        i = FindItem(NewText)
        If i < 0 Then FormError 383, "Text"
        MakeCurrent i
        RaiseClick
        Exit Property
    End If
    If NewText = Words() Then Exit Property
    PutWords NewText
    MakeCurrent -1
    Altered
    RaiseEvent Change
End Property

' The marked part of the text, in characters: error 380 with Style 2, that has no text to mark.
Private Sub Marked(ByRef First As Long, ByRef Last As Long)
    Ready
    If mEntry = 0 Then RaiseNumber 380
    If gtk_editable_get_selection_bounds(mEntry, VarPtr(First), VarPtr(Last)) = 0 Then First = gtk_editable_get_position(mEntry): Last = First
    First = UnitsAt(Words(), First): Last = UnitsAt(Words(), Last)
End Sub

Private Sub PickAll()
    Mark 0, Len(Words())
End Sub

Private Sub Mark(ByVal First As Long, ByVal Last As Long)
    Dim a As Long, b As Long
    a = CharactersAt(Words(), First): b = CharactersAt(Words(), Last)
    gtk_editable_select_region mEntry, a, b
End Sub

Public Property Get SelStart() As LongLong
    Dim a As Long, b As Long
    Marked a, b
    SelStart = a
End Property

Public Property Let SelStart(ByVal NewStart As LongLong)
    Dim a As Long, b As Long
    Marked a, b
    If NewStart < 0 Then RaiseNumber 380
    If NewStart > Len(Words()) Then NewStart = Len(Words())
    Mark NewStart, NewStart
End Property

Public Property Get SelLength() As LongLong
    Dim a As Long, b As Long
    Marked a, b
    SelLength = b - a
End Property

Public Property Let SelLength(ByVal NewLength As LongLong)
    Dim a As Long, b As Long
    Marked a, b
    If NewLength < 0 Then RaiseNumber 380
    If NewLength > Len(Words()) - a Then NewLength = Len(Words()) - a
    Mark a, a + NewLength
End Property

Public Property Get SelText() As String
    Dim a As Long, b As Long
    Marked a, b
    SelText = Mid$(Words(), a + 1, b - a)
End Property

Public Property Let SelText(ByVal NewText As String)
    Dim a As Long, b As Long, s As String
    Marked a, b
    If NewText = "" And a = b Then Exit Property
    s = Words()
    PutWords Strings.Left$(s, a) & NewText & Mid$(s, b + 1)
    Mark a + Len(NewText), a + Len(NewText)
    Altered
    RaiseEvent Change
End Property

Public Property Get Locked() As Boolean
    Ready
    Locked = mLocked
End Property

Public Property Let Locked(ByVal NewLocked As Boolean)
    Ready
    mLocked = NewLocked
    PutLock
End Property

' It is kept, but the last row may always be seen in part: GTK's lists scroll by pixels, and how high a row is depends on the theme.
Public Property Get IntegralHeight() As Boolean
    Ready
    IntegralHeight = mWhole
End Property

Friend Property Let IntegralHeight(ByVal NewWhole As Boolean)
    mWhole = NewWhole
End Property

Public Property Get Style() As Integer
    Ready
    Style = mStyle
End Property

Friend Function TakeDesign(ByVal Name As String, ByRef Value As Variant) As Boolean
    TakeDesign = True
    Select Case Name
    Case "style": Style = Value
    Case "integralheight": IntegralHeight = Value
    Case Else: TakeDesign = ListDesign(Name, Value)
    End Select
End Function

Friend Property Let Style(ByVal NewStyle As Integer)
    If NewStyle < 0 Or NewStyle > 2 Then RaiseNumber 380
    mStyle = NewStyle
End Property
