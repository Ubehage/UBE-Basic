VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkListBase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What GtkListBox and GtkComboBox share: the items. They are here, GTK has a copy of the texts that it shows (GtkStringList). A list view makes
' widgets only for the rows that are seen.
Option Explicit
Inherits GtkControl

Public Event Scroll()

Private mText() As String
Private mData() As LongLong
Private mCheck() As Byte
Private mCount As Long
Private mNew As Long              ' NewIndex
Private mSorted As Boolean
Private mFirst As LongLong        ' the items in the .frm, and their ItemData: addresses, 0 for none (compiler/FormFile.cls)
Private mFirstData As LongLong
Private mModel As LongLong        ' GtkStringList
Private mChoice As LongLong       ' its selection: GtkSingleSelection or GtkMultiSelection; 0: a GtkDropDown has it
Private mView As LongLong         ' GtkListView
Private mBar As LongLong          ' its GtkAdjustment
Private mColumns As Long          ' Columns: above 0 it is a GtkGridView, that fills one column after the other and scrolls sideways
Private mKind As Long             ' MultiSelect
Private mNow As Long              ' ListIndex where several can be chosen
Private mTopAsked As Long         ' TopIndex before the rows had their height; -1 none
Private mSeen As Long             ' the item that was to be seen before that; -1 none
Private mThere As Long            ' how many items GTK has; the others are at the end and go there together, for speed
Private mFlush As Long            ' GLib's timer for that, and what it is told with
Private mBlock As LongLong
Private mTopSeen As Long
Private mHushed As Long           ' above 0: what GTK tells now comes from the program's own doing
Private mWasOn As Boolean         ' the mouse went down on the item that was chosen already
Private mAtPress As Boolean       ' and that was chosen at once, as in VB6: Click comes when it goes up
Private mOnItem As Boolean        ' it went down on an item, once
Private mHigh As Long             ' the height of a row, in GTK's units; 0: to be asked for
Private mUp As Long               ' GLib's timer for its MouseUp, and what that is told with
Private mUpBlock As LongLong
Private mUpState As LongLong
Private mUpX As Double
Private mUpY As Double

Friend Sub ResetList()
    ResetShared vbWindowText, vbWindowBackground
    mNew = -1: mSorted = False: mFirst = 0: mFirstData = 0: mKind = 0: mColumns = 0
    mHigh = 0
    mCount = 0: mNow = -1: mTopAsked = 0: mTopSeen = 0: mHushed = 0: mSeen = -1: mThere = 0
    ReDim mText(0 To 15): ReDim mData(0 To 15): ReDim mCheck(0 To 15)
End Sub

Friend Sub CopyList(ByVal Other As GtkControl)
    Dim o As GtkListBase
    CopyControl Other
    Set o = Other
    mSorted = o.Sorted: mKind = o.OwnKind: mColumns = o.OwnColumns
End Sub

Friend Property Get OwnKind() As Long
    OwnKind = mKind
End Property

Friend Property Let OwnKind(ByVal NewKind As Long)
    If NewKind < 0 Or NewKind > 2 Then RaiseNumber 380
    mKind = NewKind
End Property

Friend Property Get OwnColumns() As Long
    OwnColumns = mColumns
End Property

Friend Property Let OwnColumns(ByVal NewColumns As Long)
    mColumns = NewColumns
    ColumnsAgain
End Property

' Its items have check boxes.
Friend Property Get HasChecks() As Boolean
End Property

Friend Sub Ended()
    EndList
End Sub

Friend Sub EndList()
    If mFlush <> 0 Then TimeEnds mFlush, mBlock
    mFlush = 0
    If mUp <> 0 Then TimeEnds mUp, mUpBlock
    mUp = 0
    mModel = 0: mChoice = 0: mView = 0: mBar = 0
End Sub

' ---------------------------------------------------------------- GTK's side

Friend Function MakeModel() As LongLong
    mModel = gtk_string_list_new(0)
    MakeModel = mModel
End Function

' A list view of the items in a box with a bar.
Friend Function MakeView() As LongLong
    Dim f As LongLong, w As LongLong, me_ As LongLong
    me_ = ObjPtr(Me)
    f = MakeModel()
    If mKind > 0 Then
        mChoice = gtk_multi_selection_new(f)
    Else
        mChoice = gtk_single_selection_new(f)
        gtk_single_selection_set_autoselect mChoice, 0
        gtk_single_selection_set_can_unselect mChoice, 0
    End If
    f = MakeRows()
    If mColumns > 0 Then
        mView = gtk_grid_view_new(mChoice, f)
        gtk_orientable_set_orientation mView, 0                                ' GTK_ORIENTATION_HORIZONTAL
        gtk_grid_view_set_max_columns mView, 1000                              ' (as many in a column as have room)
    Else
        mView = gtk_list_view_new(mChoice, f)
    End If
    w = gtk_scrolled_window_new()
    gtk_scrolled_window_set_overlay_scrolling w, 0
    gtk_scrolled_window_set_policy w, IIf(mColumns > 0, 1, 2), IIf(mColumns > 0, 2, 1)     ' GTK_POLICY_NEVER, GTK_POLICY_AUTOMATIC
    gtk_scrolled_window_set_has_frame w, 1
    gtk_scrolled_window_set_child w, mView
    If mColumns > 0 Then mBar = gtk_scrolled_window_get_hadjustment(w) Else mBar = gtk_scrolled_window_get_vadjustment(w)
    Listen mChoice, "selection-changed", me_, sgSelected, 5
    Listen mBar, "value-changed", me_, sgScrolled
    Listen mBar, "changed", me_, sgBarSized
    MakeView = w
End Function

Friend Property Get View() As LongLong
    View = mView
End Property

' What makes the widgets of the rows, and fills them.
Friend Function MakeRows() As LongLong
    MakeRows = gtk_signal_list_item_factory_new()
    Listen MakeRows, "setup", ObjPtr(Me), sgSetup, 1
    Listen MakeRows, "bind", ObjPtr(Me), sgBind, 1
End Function

' Its rows have pictures: which one (GtkPictures.ListIcon), and how far from the edge.
Friend Property Get HasIcons() As Boolean
End Property

Friend Sub IconFor(ByVal At As Long, ByRef Icon As Long, ByRef Inset As Long)
End Sub

' A widget for a row: a label, with a box to be checked or a picture before it.
Private Sub SetUp(ByVal Row As LongLong)
    Dim c As LongLong, l As LongLong, b As LongLong
    l = gtk_label_new(0)
    gtk_label_set_xalign l, 0
    c = l
    If HasChecks Then
        c = gtk_box_new(0, 4)
        b = gtk_check_button_new()
        gtk_widget_set_focusable b, 0
        g_object_set_data b, U("ube-row"), Row
        Listen b, "toggled", ObjPtr(Me), sgToggled
        gtk_box_append c, b
        gtk_box_append c, l
    ElseIf HasIcons Then
        c = gtk_box_new(0, 5)
        b = gtk_image_new()
        gtk_image_set_pixel_size b, 16
        gtk_box_append c, b
        gtk_box_append c, l
    End If
    g_object_set_data c, U("ube-row"), Row
    If mColumns > 0 Then
        gtk_label_set_ellipsize l, 3                                           ' PANGO_ELLIPSIZE_END
        gtk_widget_set_size_request c, ColumnWide(), -1
    End If
    gtk_list_item_set_child Row, c
End Sub

' The room for an item in a column: without the edges of the list (1) and of the item (4).
Private Function ColumnWide() As Long
    ColumnWide = (UnitsOf(TwipsWidth) - 2) \ mColumns - 8
    If ColumnWide < 1 Then ColumnWide = 1
End Function

' Another width or number of the columns.
Private Sub ColumnsAgain()
    Dim w As LongLong, c As LongLong
    If mView = 0 Or mColumns = 0 Then Exit Sub
    w = gtk_widget_get_first_child(mView)
    Do While w <> 0
        c = gtk_widget_get_first_child(w)
        If c <> 0 Then gtk_widget_set_size_request c, ColumnWide(), -1
        w = gtk_widget_get_next_sibling(w)
    Loop
End Sub

Friend Sub PlaceChanged()
    FitRows
    PlaceIsNew
    ColumnsAgain
End Sub

Friend Sub InkChanged()
    mHigh = 0
    PlaceChanged
End Sub

' It is only so high that no row is seen in part (IntegralHeight).
Friend Property Get WholeRows() As Boolean
End Property

' What stands above its rows, in GTK's units.
Friend Property Get AboveRows() As Long
End Property

' (In more columns GTK gives the rows all of the height.)
Friend Sub FitRows()
    Dim n As Long, rest As Long
    If mView = 0 Or mColumns > 0 Or Not WholeRows Then Exit Sub
    If mHigh = 0 Then mHigh = RowNeeds()
    If mHigh < 1 Then Exit Sub
    n = UnitsOf(TwipsHeight) - 2 - AboveRows                                   ' (its edges)
    If n <= mHigh Then Exit Sub
    rest = n Mod mHigh
    If rest > 0 Then PutHigh TwipsOf(n - rest + 2 + AboveRows)
End Sub

' What a row asks for. A list without items gets one for that.
Private Function RowNeeds() As Long
    Dim w As LongLong, none As Boolean, p(0 To 1) As LongLong
    w = gtk_widget_get_first_child(mView)
    none = w = 0
    mHushed = mHushed + 1
    If none Then
        p(0) = U("x")
        gtk_string_list_splice mModel, 0, 0, VarPtr(p(0))
        w = gtk_widget_get_first_child(mView)
    End If
    If w <> 0 Then gtk_widget_measure w, 1, -1, 0, VarPtr(RowNeeds), 0, 0
    p(0) = 0
    If none Then gtk_string_list_splice mModel, 0, 1, VarPtr(p(0))
    mHushed = mHushed - 1
End Function

' How many items stand in a column; 0: that is not known yet. (GTK gives them all of the height.)
Private Function PerColumn() As Long
    Dim w As LongLong, h As Long
    w = gtk_widget_get_first_child(mView)
    If w <> 0 Then h = gtk_widget_get_height(w)
    If h > 1 Then PerColumn = CLng(gtk_widget_get_height(mView) / h)
End Function

Private Sub Bind(ByVal Row As LongLong)
    Dim c As LongLong, at As Long, icon As Long, inset As Long
    at = gtk_list_item_get_position(Row)
    If at < 0 Or at >= mCount Then Exit Sub
    c = gtk_list_item_get_child(Row)
    If HasChecks Then
        c = gtk_widget_get_first_child(c)
        mHushed = mHushed + 1
        gtk_check_button_set_active c, mCheck(at)
        mHushed = mHushed - 1
        c = gtk_widget_get_next_sibling(c)
    ElseIf HasIcons Then
        c = gtk_widget_get_first_child(c)
        IconFor at, icon, inset
        gtk_image_set_from_paintable c, ListIcon(icon)
        gtk_widget_set_margin_start c, inset
        c = gtk_widget_get_next_sibling(c)
    End If
    gtk_label_set_text c, U(mText(at) & "")
End Sub

' The item whose row Target belongs to, -1 for none.
Private Function RowOf(ByVal Target As LongLong) As Long
    Dim p As LongLong, c As LongLong
    RowOf = -1
    Do While Target <> 0 And Target <> mView
        p = g_object_get_data(Target, U("ube-row"))
        If p = 0 Then c = gtk_widget_get_first_child(Target): If c <> 0 Then p = g_object_get_data(c, U("ube-row"))
        If p <> 0 Then RowOf = gtk_list_item_get_position(p): Exit Function
        Target = gtk_widget_get_parent(Target)
    Loop
End Function

' The row of item At, when it has a widget now.
Private Function RowWidget(ByVal At As Long) As LongLong
    Dim w As LongLong
    w = gtk_widget_get_first_child(mView)
    Do While w <> 0
        If RowOf(w) = At Then RowWidget = w: Exit Function
        w = gtk_widget_get_next_sibling(w)
    Loop
End Function

Friend Sub Reveal(ByVal At As Long)
    Dim k As Long, v As LongLong
    If mView = 0 Or At < 0 Then Exit Sub
    If RowHigh() <= 1 Then mSeen = At: Exit Sub
    v = g_variant_ref_sink(g_variant_new_uint32(At))
    k = gtk_widget_activate_action_variant(mView, U("list.scroll-to-item"), v)
    g_variant_unref v
End Sub

Friend Sub TakeFocus()
    Dim k As Long
    k = gtk_widget_grab_focus(FocusWidget)
    If mView <> 0 And FocusWidget = mView And Current() >= 0 Then FocusRow Current()
End Sub

' The keys go on from item At.
Private Sub FocusRow(ByVal At As Long)
    Dim w As LongLong, k As Long
    Reveal At
    If mView = 0 Then Exit Sub
    w = gtk_window_get_focus(FormOf().Widget)
    If w = 0 Then Exit Sub
    If w <> mView Then If gtk_widget_is_ancestor(w, mView) = 0 Then Exit Sub
    w = RowWidget(At)
    If w <> 0 Then k = gtk_widget_grab_focus(w)
End Sub

Friend Function Current() As Long
    Current = -1
    If mCount = 0 Then Exit Function
    If mKind > 0 Then
        Current = mNow
    ElseIf mChoice <> 0 Then
        Current = gtk_single_selection_get_selected(mChoice)
    ElseIf Widget <> 0 Then
        Current = gtk_drop_down_get_selected(Widget)
    End If
End Function

Friend Sub MakeCurrent(ByVal At As Long)
    Dim k As Long
    Flush
    mHushed = mHushed + 1
    If mKind > 0 Then
        mNow = At
    ElseIf mChoice <> 0 Then
        ' (newer versions of GTK choose nothing only when the user may do so too)
        If At < 0 Then gtk_single_selection_set_can_unselect mChoice, 1
        gtk_single_selection_set_selected mChoice, At
        If At < 0 Then gtk_single_selection_set_can_unselect mChoice, 0
    ElseIf Widget <> 0 Then
        gtk_drop_down_set_selected Widget, At
    End If
    If At >= 0 And mView <> 0 Then FocusRow At
    mHushed = mHushed - 1
End Sub

Friend Function IsChosen(ByVal At As Long) As Boolean
    If mKind > 0 Then IsChosen = gtk_selection_model_is_selected(mChoice, At) <> 0 Else IsChosen = Current() = At
End Function

Private Sub Choose1(ByVal At As Long, ByVal Yes As Boolean)
    Dim k As Long
    Flush
    mHushed = mHushed + 1
    If mKind = 0 Then
        If Yes Then
            MakeCurrent At
        ElseIf Current() = At Then
            MakeCurrent -1
        End If
    ElseIf Yes Then
        k = gtk_selection_model_select_item(mChoice, At, 0)
        mNow = At
    Else
        k = gtk_selection_model_unselect_item(mChoice, At)
    End If
    mHushed = mHushed - 1
End Sub

' ---------------------------------------------------------------- the items

Friend Property Get CountNow() As Long
    CountNow = mCount
End Property

' ---- OLE drag and drop: the chosen items

Friend Property Get OleKind() As Long
    OleKind = 2
End Property

Private Function ItemAt(ByVal X As Double, ByVal Y As Double) As Long
    Dim k As Long
    ItemAt = -1
    If mView = 0 Then Exit Function
    k = gtk_widget_translate_coordinates(Place, PickedFrom, X, Y, VarPtr(X), VarPtr(Y))
    ItemAt = RowOf(gtk_widget_pick(PickedFrom, X, Y, 0))
End Function

Friend Sub OleHeld(ByVal X As Double, ByVal Y As Double, ByRef Held As Variant, ByRef Effects As Long)
    Dim i As Long, n As Long, t() As String
    i = ItemAt(X, Y)
    If i < 0 Then Exit Sub
    If HasChecks And X < 24 Then Exit Sub                       ' (on the box)
    If Not IsChosen(i) Then Exit Sub
    ReDim t(0 To mCount - 1)
    For i = 0 To mCount - 1
        If IsChosen(i) Then t(n) = mText(i): n = n + 1
    Next
    ReDim Preserve t(0 To n - 1)
    HoldItems t, Held
    Effects = 1
End Sub

' As one text, an item to a line.
Friend Sub HoldItems(Texts() As String, ByRef Held As Variant)
    Held = Join(Texts, vbCrLf)
End Sub

Friend Sub OleClicked(ByVal X As Double, ByVal Y As Double)
    Dim i As Long
    i = ItemAt(X, Y)
    If i < 0 Then Exit Sub
    If mKind = 1 Then Choose1 i, Not IsChosen(i): mNow = i Else ChooseOnly i
    If GtkFocus <> ObjPtr(Me) Then TakeFocus
    FocusRow i
    mWasOn = True: mAtPress = True: mOnItem = True
End Sub

' It is the only one that is chosen.
Private Sub ChooseOnly(ByVal At As Long)
    Dim k As Long
    If mKind = 0 Then MakeCurrent At: Exit Sub
    Flush
    mHushed = mHushed + 1
    k = gtk_selection_model_select_item(mChoice, At, 1)
    mNow = At
    mHushed = mHushed - 1
End Sub

' The left button chooses an item when it goes down (not where GTK's own way is needed: a list that opens, check boxes).
Friend Property Get PicksAtPress() As Boolean
    PicksAtPress = Not HasChecks
End Property

Friend Function ItemText(ByVal At As Long) As String
    If At >= 0 And At < mCount Then ItemText = mText(At)
End Function

Friend Property Get IsHushed() As Boolean
    IsHushed = mHushed > 0
End Property

Friend Sub Hush(ByVal Yes As Boolean)
    mHushed = mHushed + IIf(Yes, 1, -1)
End Sub

Friend Property Get DataAt(ByVal At As Long) As LongLong
    DataAt = mData(At)
End Property

Friend Property Let DataAt(ByVal At As Long, ByVal NewData As LongLong)
    mData(At) = NewData
End Property

Friend Sub EmptyList()
    Dim n As Long
    n = mThere
    mCount = 0: mNow = -1
    Splice 0, n, "", False
    ReDim mText(0 To 15): ReDim mData(0 To 15): ReDim mCheck(0 To 15)
    mNew = -1
End Sub

' All items are GTK's too.
Private Sub Flush()
    Dim p() As LongLong, i As Long, n As LongLong
    If mFlush <> 0 Then TimeEnds mFlush, mBlock: mFlush = 0
    If mModel = 0 Or mThere >= mCount Then Exit Sub
    ReDim p(0 To mCount - mThere)
    For i = mThere To mCount - 1: p(i - mThere) = Utf8Of(mText(i), n): Next
    i = mThere
    mThere = mCount
    mHushed = mHushed + 1
    gtk_string_list_splice mModel, i, 0, VarPtr(p(0))
    mHushed = mHushed - 1
    For i = 0 To UBound(p) - 1: MemFree p(i): Next
End Sub

' GTK's texts at At: Gone of them go, Text comes when IsNew.
Private Sub Splice(ByVal At As Long, ByVal Gone As Long, ByRef Text As String, ByVal IsNew As Boolean)
    Dim p(0 To 1) As LongLong
    If mModel = 0 Then Exit Sub
    If IsNew And Gone = 0 And At >= mThere Then
        If mFlush = 0 Then mFlush = TimeStart(ObjPtr(Me), 0, mBlock)
        Exit Sub
    End If
    If IsNew Then p(0) = U(Text & "")
    mHushed = mHushed + 1
    gtk_string_list_splice mModel, At, Gone, VarPtr(p(0))
    mHushed = mHushed - 1
    mThere = mThere - Gone + IIf(IsNew, 1, 0)
End Sub

' Where a list that is in order has Text.
Private Function OrderOf(ByRef Text As String) As Long
    Dim a As Long, b As Long, m As Long
    b = mCount
    Do While a < b
        m = (a + b) \ 2
        If StrComp(mText(m), Text, vbTextCompare) <= 0 Then a = m + 1 Else b = m
    Loop
    OrderOf = a
End Function

' At -1: at the end, or where its order puts it.
Friend Function PutItem(ByRef NewItem As String, ByVal At As Long) As Long
    Dim i As Long, last As LongLong
    If At < 0 Then If mSorted Then At = OrderOf(NewItem) Else At = mCount
    If mCount > UBound(mText) Then
        ReDim Preserve mText(0 To 2 * mCount): ReDim Preserve mData(0 To 2 * mCount): ReDim Preserve mCheck(0 To 2 * mCount)
    End If
    If At < mCount Then
        last = MemLongLong(VarPtr(mText(mCount)))                             ' (the texts move, they are not copied)
        For i = mCount To At + 1 Step -1
            MemLongLong(VarPtr(mText(i))) = MemLongLong(VarPtr(mText(i - 1)))
            mData(i) = mData(i - 1): mCheck(i) = mCheck(i - 1)
        Next
        MemLongLong(VarPtr(mText(At))) = last
    End If
    mText(At) = NewItem: mData(At) = 0: mCheck(At) = 0
    mCount = mCount + 1
    If mNow >= At Then mNow = mNow + 1
    Splice At, 0, NewItem, True
    PutItem = At
End Function

Private Sub TakeItem(ByVal At As Long)
    Dim i As Long, first As LongLong, now As Long
    Flush
    now = Current()
    first = MemLongLong(VarPtr(mText(At)))
    For i = At To mCount - 2
        MemLongLong(VarPtr(mText(i))) = MemLongLong(VarPtr(mText(i + 1)))
        mData(i) = mData(i + 1): mCheck(i) = mCheck(i + 1)
    Next
    MemLongLong(VarPtr(mText(mCount - 1))) = first
    mText(mCount - 1) = ""
    mCount = mCount - 1
    Splice At, 1, "", False
    If mKind > 0 Then
        If mNow > At Or mNow >= mCount Then mNow = mNow - 1
    ElseIf now = At Then
        MakeCurrent -1
    End If
End Sub

Friend Function FindItem(ByRef What As String) As Long
    Dim i As Long
    For i = 0 To mCount - 1
        If StrComp(mText(i), What, vbTextCompare) = 0 Then FindItem = i: Exit Function
    Next
    FindItem = -1
End Function

' List(At) = NewItem: At the count appends. The item stays what it was otherwise: its number, its data, whether it is chosen.
Friend Sub ReplaceItem(ByVal At As Long, ByRef NewItem As String)
    Dim chosen As Boolean, now As Long
    If At < 0 Or At > mCount Then RaiseNumber 381
    If At = mCount Then mNew = PutItem(NewItem, At): Exit Sub
    Flush
    chosen = IsChosen(At): now = Current()
    mText(At) = NewItem
    Splice At, 1, NewItem, True
    If chosen Then Choose1 At, True
    If mKind > 0 Then mNow = now
End Sub

' What a .frm says of List and ItemData.
Friend Sub FirstItems(ByVal Address As LongLong)
    mFirst = Address
End Sub

Friend Sub FirstData(ByVal Address As LongLong)
    mFirstData = Address
End Sub

Friend Sub TakeFirst()
    Dim t() As String, i As Long
    If mFirst <> 0 Then
        t = FrxTexts(mFirst)
        For i = 0 To UBound(t): PutItem t(i), -1: Next
    End If
    If mFirstData = 0 Then Exit Sub
    t = FrxTexts(mFirstData)
    For i = 0 To UBound(t)
        If i < mCount Then mData(i) = CLngLng(Val(t(i)))
    Next
End Sub

' A count in two bytes, two more, then each text with its length in two bytes. (Address has the length of all first.)
Private Function FrxTexts(ByVal Address As LongLong) As String()
    Dim t() As String, b() As Byte, n As Long, i As Long, k As Long, p As LongLong
    p = Address + 8
    n = MemInteger(p) And 65535
    If n = 0 Then FrxTexts = Split(""): Exit Function
    ReDim t(0 To n - 1)
    p = p + 4
    For i = 0 To n - 1
        k = MemInteger(p) And 65535
        If k > 0 Then
            ReDim b(0 To k - 1)
            MemCopy VarPtr(b(0)), p + 2, k
            t(i) = LettersOf(b)
        End If
        p = p + 2 + k
    Next
    FrxTexts = t
End Function

' ---------------------------------------------------------------- what the user does

' The user chose an item.
Friend Sub Picked()
    RaiseClick
End Sub

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Signal = ListSignal(What, A, B, C, X, Y)
End Function

Friend Function ListSignal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Dim i As Long, k As Long
    Select Case What
    Case sgSetup: SetUp B
    Case sgBind: Bind B
    Case sgSelected
        If mHushed > 0 Then Exit Function
        If mKind > 0 Then
            i = RowOf(gtk_window_get_focus(FormOf().Widget))
            If i < 0 Then i = A
            mNow = i
        End If
        Picked
    Case sgToggled
        If mHushed > 0 Then Exit Function
        i = RowOf(A)
        If i < 0 Then Exit Function
        k = Current()
        mCheck(i) = gtk_check_button_get_active(A)
        If k <> i Then MakeCurrent i
        RaiseCheck i
        If Widget <> 0 Then Picked
    Case sgScrolled
        i = TopNow()
        If i <> mTopSeen Then mTopSeen = i: RaiseEvent Scroll
    Case sgBarSized
        ' (GTK is giving places now: what depends on them comes after that. With Columns the rows have none yet.)
        If (RowHigh() > 1 Or mColumns > 0) And (mTopAsked >= 0 Or mSeen >= 0) And mFlush = 0 Then mFlush = TimeStart(ObjPtr(Me), 0, mBlock)
    Case sgTimer
        mFlush = 0                                                  ' (it ends with this answer)
        SysFree mBlock
        Flush
        If RowHigh() <= 1 Then Exit Function
        If mTopAsked >= 0 Then i = mTopAsked: mTopAsked = -1: mTopSeen = i: PutTop i
        If mSeen >= 0 Then i = mSeen: mSeen = -1: FocusRow i
    Case sgPress
        mWasOn = False: mOnItem = False: mAtPress = False
        ListSignal = ControlSignal(What, A, B, C, X, Y)
        If ListSignal <> 0 Or A <> 1 Or mView = 0 Or Widget = 0 Then Exit Function
        i = RowOf(gtk_widget_pick(PickedFrom, X, Y, 0))
        If i < 0 Then Exit Function
        mOnItem = (B And 1) <> 0
        If mKind = 1 Then
            ' each click turns the item over, the others stay
            Choose1 i, Not IsChosen(i)
            mNow = i
            If GtkFocus <> ObjPtr(Me) Then TakeFocus
            FocusRow i
            mWasOn = True
            ListSignal = 1
        Else
            If (B And 1) = 0 Then Exit Function
            If PicksAtPress And (mKind = 0 Or ShiftIn(C) = 0) Then
                ChooseOnly i
                mWasOn = True: mAtPress = True
            ElseIf mKind = 0 Then
                mWasOn = i = Current()
            Else
                mWasOn = ShiftIn(C) = 0 And IsOnlyOne(i)
            End If
        End If
    Case sgRelease
        If GtkCarrying Or GtkCarried > 0 Then
            mWasOn = False: mOnItem = False
            ListSignal = ControlSignal(What, A, B, C, X, Y)
            Exit Function
        End If
        If IsPending And A = 1 Then EndPend: If Widget = 0 Then Exit Function
        If mOnItem And A = 1 And GtkDragging = 0 And Widget <> 0 And mUp = 0 Then
            ' (as in VB6 Click comes before MouseUp; GTK chooses the item only after this signal)
            mUpState = C: mUpX = X: mUpY = Y
            mUp = TimeStart(ObjPtr(Me), 0, mUpBlock, sgReleased)
        Else
            ListSignal = ControlSignal(What, A, B, C, X, Y)
        End If
        mOnItem = False
        If Not mWasOn Or Widget = 0 Then Exit Function
        mWasOn = False
        If HasChecks Then Exit Function
        i = RowOf(gtk_widget_pick(PickedFrom, X, Y, 0))
        If mAtPress Or mKind = 1 Or (i = Current() And i >= 0) Then Picked      ' (GTK is silent about an item that is chosen again)
    Case sgReleased
        mUp = 0                                                     ' (it ends with this answer)
        SysFree mUpBlock
        ControlSignal sgRelease, 1, 1, mUpState, mUpX, mUpY
    Case sgKeyDown
        ListSignal = ControlSignal(What, A, B, C, X, Y)
        If ListSignal = 0 And mView <> 0 Then If ListKey(KeyCodeOf(A, B), ShiftIn(C), gdk_keyval_to_unicode(A)) Then ListSignal = 1
    Case Else
        ListSignal = ControlSignal(What, A, B, C, X, Y)
    End Select
End Function

' Item At is chosen and no other one.
Private Function IsOnlyOne(ByVal At As Long) As Boolean
    Dim i As Long
    If Not IsChosen(At) Then Exit Function
    For i = 0 To mCount - 1
        If i <> At Then If IsChosen(i) Then Exit Function
    Next
    IsOnlyOne = True
End Function

' The widget that the mouse's place counts from.
Friend Property Get PickedFrom() As LongLong
    PickedFrom = Widget
End Property

Friend Sub RaiseCheck(ByVal At As Long)
End Sub

' The keys that GTK's list does not have: a letter goes to the next item that begins with it; and those of MultiSelect 1 and of check boxes.
Friend Function ListKey(ByVal Key As Integer, ByVal Shift As Integer, ByVal Letter As Long) As Boolean
    Dim i As Long, k As Long, n As Long, was As Long
    If mCount = 0 Or (Shift And 6) <> 0 Then Exit Function
    was = Current()
    If Key = 32 And (HasChecks Or mKind = 1) Then
        If was < 0 Then Exit Function
        ListKey = True
        If HasChecks Then
            TurnCheck was
            If Widget <> 0 Then Picked
        Else
            Choose1 was, Not IsChosen(was): Picked
        End If
        Exit Function
    End If
    n = -1
    If mKind = 1 Or mView = 0 Then
        Select Case Key
        Case 33: n = was - 10
        Case 34: n = was + 10
        Case 35: n = mCount - 1
        Case 36: n = 0
        Case 38: n = was - 1
        Case 37: If mColumns > 0 Then n = was - PerColumn()
        Case 39: If mColumns > 0 Then n = was + PerColumn()
        Case 40: n = was + 1
        End Select
        If Key >= 33 And Key <= 40 And ((Key <> 37 And Key <> 39) Or mColumns > 0) Then
            If n < 0 Then n = 0
            If n >= mCount Then n = mCount - 1
        End If
    End If
    If n < 0 And Letter > 32 Then
        For i = 1 To mCount
            k = (was + i) Mod mCount
            If StrComp(Strings.Left$(mText(k), 1), ChrW$(Letter And &HFFFF&), vbTextCompare) = 0 Then n = k: Exit For
        Next
    End If
    If n < 0 Then Exit Function
    ListKey = True
    If n = was Then Exit Function
    If mKind = 1 Then mNow = n: FocusRow n: Exit Function
    MakeCurrent n
    If mKind = 2 Then k = gtk_selection_model_select_item(mChoice, n, 1): Exit Function
    Picked
End Function

Friend Property Get IsChecked(ByVal At As Long) As Boolean
    IsChecked = mCheck(At) <> 0
End Property

Friend Sub TurnCheck(ByVal At As Long)
    Dim w As LongLong
    mCheck(At) = 1 - mCheck(At)
    w = RowWidget(At)
    If w <> 0 Then
        mHushed = mHushed + 1
        gtk_check_button_set_active gtk_widget_get_first_child(gtk_widget_get_first_child(w)), mCheck(At)
        mHushed = mHushed - 1
    End If
    RaiseCheck At
End Sub

' ---- the first row that is seen. All are of the same height; and with Columns the first column, all of the same width

Private Function RowHigh() As Double
    Dim n As Long
    If mBar = 0 Or mThere = 0 Then Exit Function
    n = mThere
    If mColumns > 0 Then
        n = PerColumn()
        If n = 0 Then Exit Function
        n = (mThere + n - 1) \ n
    End If
    RowHigh = gtk_adjustment_get_upper(mBar) / n
End Function

Friend Function TopNow() As Long
    If mTopAsked >= 0 Then TopNow = mTopAsked: Exit Function
    If RowHigh() > 1 Then TopNow = Int(gtk_adjustment_get_value(mBar) / RowHigh() + 0.5)
    If mColumns > 0 And mView <> 0 Then TopNow = TopNow * PerColumn()
End Function

Friend Sub PutTop(ByVal At As Long)
    Flush
    If RowHigh() <= 1 Then mTopAsked = At: Exit Sub
    If mColumns > 0 Then At = At \ PerColumn()
    gtk_adjustment_set_value mBar, At * RowHigh()
End Sub

' ---------------------------------------------------------------- the members

Public Property Get ListCount() As Long
    Ready
    ListCount = mCount
End Property

Public Property Get ListIndex() As Long
    Ready
    ListIndex = Current()
End Property

Public Property Let ListIndex(ByVal NewIndex As Long)
    Ready
    If NewIndex < -1 Or NewIndex >= mCount Then RaiseNumber 380
    If NewIndex = Current() Then Exit Property
    MakeCurrent NewIndex
    Picked
End Property

Public Property Get TopIndex() As Long
    Ready
    TopIndex = TopNow()
End Property

Public Property Let TopIndex(ByVal NewTop As Long)
    Ready
    If NewTop < 0 Or NewTop >= mCount Then RaiseNumber 380
    PutTop NewTop
End Property

Public Property Get NewIndex() As Long
    Ready
    NewIndex = mNew
End Property

Public Sub AddItem(ByVal Item As String, Optional Index As Variant)
    Dim i As Long
    Ready
    i = -1
    If Not IsMissing(Index) Then
        i = Index
        If i < 0 Or i > mCount Then RaiseNumber 5
    End If
    mNew = PutItem(Item, i)
End Sub

Public Sub RemoveItem(ByVal Index As Long)
    Ready
    If Index < 0 Or Index >= mCount Then RaiseNumber 5
    TakeItem Index
    mNew = -1
End Sub

Public Sub Clear()
    Ready
    EmptyList
End Sub

Public Property Get ItemData(ByVal Index As Long) As LongPtr
    Ready
    If Index < 0 Or Index >= mCount Then RaiseNumber 381
    ItemData = mData(Index)
End Property

Public Property Let ItemData(ByVal Index As Long, ByVal NewData As LongPtr)
    Ready
    If Index < 0 Or Index >= mCount Then RaiseNumber 381
    mData(Index) = NewData
End Property

Public Property Get List(ByVal Index As Long) As String
    Ready
    List = ItemText(Index)
End Property

Public Property Let List(ByVal Index As Long, ByVal NewItem As String)
    Ready
    ReplaceItem Index, NewItem
End Property

Public Property Get Sorted() As Boolean
    Ready
    Sorted = mSorted
End Property

Friend Function ListDesign(ByVal Name As String, ByRef Value As Variant) As Boolean
    ListDesign = True
    Select Case Name
    Case "sorted": Sorted = Value
    Case "list": mGivenItems = WithLength(Value): FirstItems VarPtr(mGivenItems(0))
    Case "itemdata": mGivenData = WithLength(Value): FirstData VarPtr(mGivenData(0))
    Case Else: ListDesign = False
    End Select
End Function

Private mGivenItems() As Byte     ' List and ItemData as FrxTexts reads them: the length in 8 bytes, then what the .frx has
Private mGivenData() As Byte

Private Function WithLength(ByRef Value As Variant) As Byte()
    Dim b() As Byte, a() As Byte
    a = Value
    ReDim b(0 To UBound(a) + 12)                                              ' (four more: an empty one is a count of 0)
    MemLongLong(VarPtr(b(0))) = UBound(a) + 1
    If UBound(a) >= 0 Then MemCopy VarPtr(b(8)), VarPtr(a(0)), UBound(a) + 1
    WithLength = b
End Function

Friend Property Let Sorted(ByVal NewSorted As Boolean)
    mSorted = NewSorted
End Property

' ---- for GtkListBox.Selected

Friend Sub ChooseOne(ByVal At As Long, ByVal Yes As Boolean)
    Choose1 At, Yes
End Sub
