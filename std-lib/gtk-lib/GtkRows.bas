Attribute VB_Name = "GtkRows"
' The rows of lists (GtkListBase). GTK makes widgets only for those that are seen, and asks for what they show while it lays out: so that is at hand on its own
' thread, in a block for each list. Its items are two numbers each: a picture (GTK's, or 0), and how far that is from the edge and whether the item is checked.
Option Explicit

Private Const LQ_MODEL As Long = 0
Private Const LQ_ITEMS As Long = 8
Private Const LQ_COUNT As Long = 16
Private Const LQ_ROOM As Long = 24
Private Const LQ_CHECKS As Long = 32
Private Const LQ_ICONS As Long = 40
Private Const LQ_WIDE As Long = 48        ' of a column, -1 with only one
Private Const LQ_OWNER As Long = 56
Private Const LQ_HOME As Long = 64
Private Const LQ_SIZE As Long = 72

Private mOwn As Long                      ' above 0: a check box gets its state from the library

' What makes the widgets of the rows of Model for Owner, and fills them; Rows is the block.
Public Function RowsFor(ByVal Model As LongLong, ByVal Owner As LongLong, ByVal Checks As Boolean, ByVal Icons As Boolean, ByVal Wide As Long, ByRef Rows As LongLong) As LongLong
    Dim b(0 To 1) As LongLong
    Rows = SysAlloc(LQ_SIZE)
    If Rows = 0 Then RaiseNumber 7
    MemZero Rows, LQ_SIZE
    MemLongLong(Rows + LQ_MODEL) = Model
    MemLongLong(Rows + LQ_CHECKS) = -CLng(Checks): MemLongLong(Rows + LQ_ICONS) = -CLng(Icons): MemLongLong(Rows + LQ_WIDE) = Wide
    MemLongLong(Rows + LQ_OWNER) = Owner: MemLongLong(Rows + LQ_HOME) = GtkHome()
    b(0) = Rows
    GtkRun AddressOf MakesRows, VarPtr(b(0))
    RowsFor = b(1)
End Function

Private Function MakesRows(ByVal B As LongPtr) As Long
    Dim f As LongLong
    f = gtk_signal_list_item_factory_new()
    g_signal_connect_data f, U("setup"), AddressOf SetsUp, MemLongLong(B), 0, 0
    g_signal_connect_data f, U("bind"), AddressOf Binds, MemLongLong(B), 0, 0
    g_object_set_data_full f, U("ube-rows"), MemLongLong(B), AddressOf FreesRows
    MemLongLong(B + 8) = f
End Function

Private Sub FreesRows(ByVal Rows As LongPtr)
    If MemLongLong(Rows + LQ_ITEMS) <> 0 Then SysFree MemLongLong(Rows + LQ_ITEMS)
    SysFree Rows
End Sub

' A widget for a row: a label, with a box to be checked or a picture before it.
Private Sub SetsUp(ByVal Factory As LongPtr, ByVal Row As LongPtr, ByVal Rows As LongPtr)
    Dim c As LongLong, l As LongLong, b As LongLong
    l = gtk_label_new(0)
    gtk_label_set_xalign l, 0
    c = l
    If MemLongLong(Rows + LQ_CHECKS) <> 0 Then
        c = gtk_box_new(0, 4)
        b = gtk_check_button_new()
        gtk_widget_set_focusable b, 0
        g_object_set_data b, U("ube-row"), Row
        g_signal_connect_data b, U("toggled"), AddressOf Turned, Rows, 0, 0
        gtk_box_append c, b
        gtk_box_append c, l
    ElseIf MemLongLong(Rows + LQ_ICONS) <> 0 Then
        c = gtk_box_new(0, 5)
        b = gtk_image_new()
        gtk_image_set_pixel_size b, 16
        gtk_box_append c, b
        gtk_box_append c, l
    End If
    g_object_set_data c, U("ube-row"), Row
    If MemLongLong(Rows + LQ_WIDE) >= 0 Then
        gtk_label_set_ellipsize l, 3                                           ' PANGO_ELLIPSIZE_END
        gtk_widget_set_size_request c, MemLongLong(Rows + LQ_WIDE), -1
    End If
    gtk_list_item_set_child Row, c
End Sub

Private Sub Binds(ByVal Factory As LongPtr, ByVal Row As LongPtr, ByVal Rows As LongPtr)
    Dim c As LongLong, at As Long, p As LongLong
    at = gtk_list_item_get_position(Row)
    If at < 0 Or at >= MemLongLong(Rows + LQ_COUNT) Then Exit Sub
    p = MemLongLong(Rows + LQ_ITEMS) + 16^ * at
    c = gtk_list_item_get_child(Row)
    If MemLongLong(Rows + LQ_CHECKS) <> 0 Then
        c = gtk_widget_get_first_child(c)
        Turns c, MemLong(p + 12)
        c = gtk_widget_get_next_sibling(c)
    ElseIf MemLongLong(Rows + LQ_ICONS) <> 0 Then
        c = gtk_widget_get_first_child(c)
        gtk_image_set_from_paintable c, MemLongLong(p)
        gtk_widget_set_margin_start c, MemLong(p + 8)
        c = gtk_widget_get_next_sibling(c)
    End If
    gtk_label_set_text c, gtk_string_object_get_string(gtk_list_item_get_item(Row))
End Sub

Private Sub Turns(ByVal Box As LongLong, ByVal IsOn As Long)
    mOwn = mOwn + 1
    gtk_check_button_set_active Box, IsOn
    mOwn = mOwn - 1
End Sub

' The user turned a check box: the list is told which item that is (A) and how it is now (B).
Private Sub Turned(ByVal Box As LongPtr, ByVal Rows As LongPtr)
    Dim at As Long, r As LongLong
    If mOwn > 0 Then Exit Sub
    at = gtk_list_item_get_position(g_object_get_data(Box, U("ube-row")))
    If at < 0 Or at >= MemLongLong(Rows + LQ_COUNT) Then Exit Sub
    MemLong(MemLongLong(Rows + LQ_ITEMS) + 16^ * at + 12) = gtk_check_button_get_active(Box)
    r = NewRecord(MemLongLong(Rows + LQ_OWNER), sgToggled)
    If r = 0 Then Exit Sub
    MemLongLong(r + RQ_A) = at
    MemLongLong(r + RQ_B) = gtk_check_button_get_active(Box)
    TellHome MemLongLong(Rows + LQ_HOME), r
End Sub

' In Model Gone items go from At on, and Count others come: their Texts (addresses, with a 0 behind the last one) and their numbers. Rows 0: GTK shows them by itself.
Public Sub RowsSplice(ByVal Rows As LongLong, ByVal Model As LongLong, ByVal At As Long, ByVal Gone As Long, ByVal Texts As LongLong, ByVal Count As Long, ByVal Items As LongLong)
    Dim b(0 To 6) As LongLong
    b(0) = Rows: b(1) = Model: b(2) = At: b(3) = Gone: b(4) = Texts: b(5) = Count: b(6) = Items
    GtkRun AddressOf Splices, VarPtr(b(0))
End Sub

Private Function Splices(ByVal B As LongPtr) As Long
    Dim r As LongLong, n As LongLong, at As LongLong, gone As LongLong, more As LongLong, p As LongLong
    r = MemLongLong(B): at = MemLongLong(B + 16): gone = MemLongLong(B + 24): more = MemLongLong(B + 40)
    If r <> 0 Then
        n = MemLongLong(r + LQ_COUNT)
        If n - gone + more > MemLongLong(r + LQ_ROOM) Then
            MemLongLong(r + LQ_ROOM) = (n - gone + more) * 2 + 16
            p = SysAlloc(16 * MemLongLong(r + LQ_ROOM))
            If p = 0 Then RaiseNumber 7
            If n > 0 Then MemCopy p, MemLongLong(r + LQ_ITEMS), 16 * n
            If MemLongLong(r + LQ_ITEMS) <> 0 Then SysFree MemLongLong(r + LQ_ITEMS)
            MemLongLong(r + LQ_ITEMS) = p
        End If
        p = MemLongLong(r + LQ_ITEMS) + 16 * at
        If gone <> more And n > at + gone Then MemCopy p + 16 * more, p + 16 * gone, 16 * (n - at - gone)
        If more > 0 Then MemCopy p, MemLongLong(B + 48), 16 * more
        MemLongLong(r + LQ_COUNT) = n - gone + more
    End If
    gtk_string_list_splice MemLongLong(B + 8), at, gone, MemLongLong(B + 32)
End Function

' The columns of View have another width.
Public Sub RowsWide(ByVal Rows As LongLong, ByVal View As LongLong, ByVal Wide As Long)
    Dim b(0 To 2) As LongLong
    b(0) = Rows: b(1) = View: b(2) = Wide
    GtkRun AddressOf Widens, VarPtr(b(0))
End Sub

Private Function Widens(ByVal B As LongPtr) As Long
    Dim w As LongLong, c As LongLong
    MemLongLong(MemLongLong(B) + LQ_WIDE) = MemLongLong(B + 16)
    w = gtk_widget_get_first_child(MemLongLong(B + 8))
    Do While w <> 0
        c = gtk_widget_get_first_child(w)
        If c <> 0 Then gtk_widget_set_size_request c, MemLongLong(B + 16), -1
        w = gtk_widget_get_next_sibling(w)
    Loop
End Function

' Item At of View is checked or not.
Public Sub RowChecks(ByVal Rows As LongLong, ByVal View As LongLong, ByVal At As Long, ByVal IsOn As Long)
    Dim b(0 To 3) As LongLong
    b(0) = Rows: b(1) = View: b(2) = At: b(3) = IsOn
    GtkRun AddressOf Checks, VarPtr(b(0))
End Sub

Private Function Checks(ByVal B As LongPtr) As Long
    Dim w As LongLong
    If MemLongLong(B + 16) < MemLongLong(MemLongLong(B) + LQ_COUNT) Then MemLong(MemLongLong(MemLongLong(B) + LQ_ITEMS) + 16 * MemLongLong(B + 16) + 12) = MemLongLong(B + 24)
    w = RowWidget(MemLongLong(B + 8), MemLongLong(B + 16))
    If w <> 0 Then Turns gtk_widget_get_first_child(gtk_widget_get_first_child(w)), MemLongLong(B + 24)
End Function

' The item whose row Target belongs to, -1 for none.
Private Function RowOf(ByVal View As LongLong, ByVal Target As LongLong) As Long
    Dim p As LongLong, c As LongLong
    RowOf = -1
    Do While Target <> 0 And Target <> View
        p = g_object_get_data(Target, U("ube-row"))
        If p = 0 Then c = gtk_widget_get_first_child(Target): If c <> 0 Then p = g_object_get_data(c, U("ube-row"))
        If p <> 0 Then RowOf = gtk_list_item_get_position(p): Exit Function
        Target = gtk_widget_get_parent(Target)
    Loop
End Function

' The row of item At, when it has a widget now.
Private Function RowWidget(ByVal View As LongLong, ByVal At As Long) As LongLong
    Dim w As LongLong
    w = gtk_widget_get_first_child(View)
    Do While w <> 0
        If RowOf(View, w) = At Then RowWidget = w: Exit Function
        w = gtk_widget_get_next_sibling(w)
    Loop
End Function

' The item at a place of From, -1 for none.
Public Function RowAt(ByVal View As LongLong, ByVal From As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Dim b(0 To 4) As LongLong
    b(0) = View: b(1) = From
    DoubleAt(VarPtr(b(2))) = X: DoubleAt(VarPtr(b(3))) = Y
    GtkRun AddressOf FindsRow, VarPtr(b(0))
    RowAt = b(4)
End Function

Private Function FindsRow(ByVal B As LongPtr) As Long
    MemLongLong(B + 32) = RowOf(MemLongLong(B), gtk_widget_pick(MemLongLong(B + 8), DoubleAt(B + 16), DoubleAt(B + 24), 0))
End Function

' The item that has the keys in Window, -1 for none.
Public Function RowWithKeys(ByVal View As LongLong, ByVal Window As LongLong) As Long
    Dim b(0 To 2) As LongLong
    b(0) = View: b(1) = Window
    GtkRun AddressOf FindsKeys, VarPtr(b(0))
    RowWithKeys = b(2)
End Function

Private Function FindsKeys(ByVal B As LongPtr) As Long
    MemLongLong(B + 16) = RowOf(MemLongLong(B), gtk_window_get_focus(MemLongLong(B + 8)))
End Function

' The keys go on from item At, when View has them.
Public Sub RowTakesKeys(ByVal View As LongLong, ByVal Window As LongLong, ByVal At As Long)
    Dim b(0 To 2) As LongLong
    b(0) = View: b(1) = Window: b(2) = At
    GtkRun AddressOf GivesKeys, VarPtr(b(0))
End Sub

Private Function GivesKeys(ByVal B As LongPtr) As Long
    Dim w As LongLong, k As Long
    w = gtk_window_get_focus(MemLongLong(B + 8))
    If w = 0 Then Exit Function
    If w <> MemLongLong(B) Then If gtk_widget_is_ancestor(w, MemLongLong(B)) = 0 Then Exit Function
    w = RowWidget(MemLongLong(B), MemLongLong(B + 16))
    If w <> 0 Then k = gtk_widget_grab_focus(w)
End Function

' What a row asks for. A list without items gets one for that.
Public Function RowNeeds(ByVal View As LongLong, ByVal Model As LongLong) As Long
    Dim b(0 To 2) As LongLong
    b(0) = View: b(1) = Model
    GtkRun AddressOf Measures, VarPtr(b(0))
    RowNeeds = b(2)
End Function

Private Function Measures(ByVal B As LongPtr) As Long
    Dim w As LongLong, none As Boolean, p(0 To 1) As LongLong, n As Long
    w = gtk_widget_get_first_child(MemLongLong(B))
    none = w = 0
    If none Then
        p(0) = U("x")
        gtk_string_list_splice MemLongLong(B + 8), 0, 0, VarPtr(p(0))
        w = gtk_widget_get_first_child(MemLongLong(B))
    End If
    If w <> 0 Then gtk_widget_measure w, 1, -1, 0, VarPtr(n), 0, 0
    p(0) = 0
    If none Then gtk_string_list_splice MemLongLong(B + 8), 0, 1, VarPtr(p(0))
    MemLongLong(B + 16) = n
End Function

' How many items stand in a column; 0: that is not known yet. (GTK gives them all of the height.)
Public Function RowsInColumn(ByVal View As LongLong) As Long
    Dim b(0 To 1) As LongLong
    b(0) = View
    GtkRun AddressOf CountsColumn, VarPtr(b(0))
    RowsInColumn = b(1)
End Function

Private Function CountsColumn(ByVal B As LongPtr) As Long
    Dim w As LongLong, h As Long
    w = gtk_widget_get_first_child(MemLongLong(B))
    If w <> 0 Then h = gtk_widget_get_height(w)
    If h > 1 Then MemLongLong(B + 8) = CLng(gtk_widget_get_height(MemLongLong(B)) / h)
End Function
