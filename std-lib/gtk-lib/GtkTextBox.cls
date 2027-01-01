VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkTextBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' TextBox: GtkEntry, with MultiLine GtkTextView.
Option Explicit
Inherits GtkControl
Shows DataSource DataField DataMember DataChanged DataFormat

Public Event Change()

Private mText As String           ' until there is a widget
Private mAlign As Long
Private mBorder As Long
Private mMulti As Boolean
Private mBars As Long
Private mLocked As Boolean
Private mMax As Long
Private mSecret As String
Private mHideSel As Boolean
Private mQuiet As Boolean         ' the text is being set by code
Private mView As LongLong         ' with MultiLine: the text in the box with the bars, and its buffer
Private mBuffer As LongLong
Private mTyped As Boolean         ' a key of a character or Ctrl+V went down and no other one since
Private mLength As LongLong       ' of the text at the last Change
Private mOwed As Long             ' a Change that waits for what comes in place of the selected text: GLib's timer, and what it is told with
Private mBlock As LongLong
Private mFirst As Long            ' what the user drags: from here to there, in characters of GTK
Private mLast As Long

Friend Property Get BoundValue() As Variant
    BoundValue = TextNow()
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
    Text = TextOfField(NewValue)
End Property

Friend Sub Reset()
    ResetShared vbWindowText, vbWindowBackground
    mText = "": mAlign = 0: mBorder = 1: mMulti = False: mBars = 0: mLocked = False: mMax = 0: mSecret = "": mHideSel = True
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkTextBox
    CopyControl Other
    Set o = Other
    mText = o.Text: mAlign = o.Alignment: mBorder = o.BorderStyle: mMulti = o.MultiLine: mBars = o.ScrollBars
    mLocked = o.Locked: mMax = o.MaxLength: mSecret = o.PasswordChar: mHideSel = o.HideSelection
End Sub

Friend Sub Build()
    Dim w As LongLong
    If mMulti Then
        w = gtk_scrolled_window_new()
        gtk_scrolled_window_set_overlay_scrolling w, 0
        gtk_scrolled_window_set_policy w, IIf((mBars And 1) <> 0, 0, 3), IIf((mBars And 2) <> 0, 0, 3)     ' GTK_POLICY_ALWAYS, GTK_POLICY_EXTERNAL
        mView = gtk_text_view_new()
        mBuffer = gtk_text_view_get_buffer(mView)
        gtk_text_view_set_accepts_tab mView, 0
        gtk_text_view_set_wrap_mode mView, IIf((mBars And 1) <> 0, 0, 3)
        gtk_scrolled_window_set_child w, mView
        gtk_scrolled_window_set_has_frame w, mBorder
        Listen mBuffer, "insert-text", ObjPtr(Me), sgInsert, 7
    Else
        w = gtk_entry_new()
        gtk_editable_set_width_chars w, 1
        gtk_entry_set_has_frame w, mBorder
        gtk_entry_set_max_length w, mMax
    End If
    PutWidget w, True
    PutLook
    mQuiet = True
    PutAll mText
    mQuiet = False
    mText = ""
    Listen IIf(mMulti, mBuffer, w), "changed", ObjPtr(Me), sgChanged
End Sub

Friend Sub Ended()
    DropOwed
    mView = 0: mBuffer = 0
End Sub

Private Sub PutLook()
    If Widget = 0 Then Exit Sub
    If mMulti Then
        gtk_text_view_set_justification mView, mAlign
        gtk_text_view_set_editable mView, IIf(mLocked, 0, 1)
    Else
        gtk_entry_set_alignment Widget, Choose(mAlign + 1, 0, 1, 0.5)
        gtk_editable_set_editable Widget, IIf(mLocked, 0, 1)
        gtk_entry_set_visibility Widget, IIf(mSecret = "", 1, 0)
        If mSecret <> "" Then gtk_entry_set_invisible_char Widget, AscW(mSecret) And &HFFFF&
    End If
End Sub

Friend Property Get FocusWidget() As LongLong
    FocusWidget = IIf(mMulti, mView, Widget)
End Property

Friend Function BackParts() As String
    BackParts = IIf(mMulti, " textview text", "")
End Function

Friend Property Get TakesEnter() As Boolean
    TakesEnter = mMulti
End Property

Friend Property Get ClicksItself() As Boolean
    ClicksItself = True
End Property

' The text of GTK has LF only.
Private Sub PutAll(ByVal Text As String)
    If mMulti Then
        gtk_text_buffer_set_text mBuffer, U(Replace(Text, vbCrLf, vbLf)), -1
        ' (the cursor stands at the end then, in VB6 at the beginning)
        Pick 0, 0
    Else
        gtk_editable_set_text Widget, U(Text & "")
    End If
End Sub

Private Function TextNow() As String
    Dim a(0 To 9) As LongLong, b(0 To 9) As LongLong, p As LongLong
    If Widget = 0 Then TextNow = mText: Exit Function
    If Not mMulti Then TextNow = GtkText(gtk_editable_get_text(Widget)): Exit Function
    gtk_text_buffer_get_bounds mBuffer, VarPtr(a(0)), VarPtr(b(0))
    p = gtk_text_buffer_get_text(mBuffer, VarPtr(a(0)), VarPtr(b(0)), 1)
    TextNow = Replace(GtkText(p), vbLf, vbCrLf)
    g_free p
End Function

' What is selected, in characters of GTK; without a selection both are the cursor.
Private Sub Picked(ByRef First As Long, ByRef Last As Long)
    Dim a(0 To 9) As LongLong, b(0 To 9) As LongLong
    First = 0: Last = 0
    If Widget = 0 Then Exit Sub
    If mMulti Then
        If gtk_text_buffer_get_selection_bounds(mBuffer, VarPtr(a(0)), VarPtr(b(0))) >= 0 Then First = gtk_text_iter_get_offset(VarPtr(a(0))): Last = gtk_text_iter_get_offset(VarPtr(b(0)))
    ElseIf gtk_editable_get_selection_bounds(Widget, VarPtr(First), VarPtr(Last)) = 0 Then
        First = gtk_editable_get_position(Widget): Last = First
    End If
End Sub

Private Sub Pick(ByVal First As Long, ByVal Last As Long)
    Dim a(0 To 9) As LongLong, b(0 To 9) As LongLong
    If mMulti Then
        gtk_text_buffer_get_iter_at_offset mBuffer, VarPtr(a(0)), First
        gtk_text_buffer_get_iter_at_offset mBuffer, VarPtr(b(0)), Last
        gtk_text_buffer_select_range mBuffer, VarPtr(b(0)), VarPtr(a(0))
        gtk_text_view_scroll_mark_onscreen mView, gtk_text_buffer_get_insert(mBuffer)
    Else
        gtk_editable_select_region Widget, First, Last
    End If
    If First <> Last Then GtkSys.KeepChoice IIf(mMulti, mBuffer, Widget), mMulti, First, Last, FormOf().Handle
End Sub

' A place in GTK's text as one in the String, and back: a line end is one character there and two here.
Private Function ToUnits(ByVal Text As String, ByVal At As Long) As Long
    If Not mMulti Then ToUnits = UnitsAt(Text, At) Else ToUnits = Len(Replace(Strings.Left$(Replace(Text, vbCrLf, vbLf), UnitsAt(Replace(Text, vbCrLf, vbLf), At)), vbLf, vbCrLf))
End Function

Private Function ToPlace(ByVal Text As String, ByVal At As Long) As Long
    If Not mMulti Then ToPlace = CharactersAt(Text, At) Else Text = Replace(Strings.Left$(Text, At), vbCrLf, vbLf): ToPlace = CharactersAt(Text, Len(Text))
End Function

Private Sub Insert(ByVal Text As String)
    Dim a As Long, b As Long, k As Long
    If mMulti Then
        k = gtk_text_buffer_delete_selection(mBuffer, 0, 1)
        gtk_text_buffer_insert_at_cursor mBuffer, U(Replace(Text, vbCrLf, vbLf)), -1
    Else
        Picked a, b
        If b > a Then gtk_editable_delete_text Widget, a, b
        gtk_editable_insert_text Widget, U(Text & ""), -1, VarPtr(a)
        gtk_editable_set_position Widget, a
    End If
End Sub

' ---- OLE drag and drop: the selected text

Friend Property Get OleKind() As Long
    OleKind = 1
End Property

Private Function CountOf() As Long
    Dim s As String
    If mMulti Then CountOf = gtk_text_buffer_get_char_count(mBuffer) Else s = TextNow(): CountOf = CharactersAt(s, Len(s))
End Function

' The place between two characters that is nearest to one on the control; Whole: the character there, -1 for none.
Private Function CharAt(ByVal X As Double, ByVal Y As Double, ByVal Whole As Boolean) As Long
    Dim a(0 To 9) As LongLong, k As Long, bx As Long, by_ As Long, after As Long
    If Not mMulti Then CharAt = EntryAt(Widget, Place, X, Y, CountOf(), Whole): Exit Function
    k = gtk_widget_translate_coordinates(Place, mView, X, Y, VarPtr(X), VarPtr(Y))
    gtk_text_view_window_to_buffer_coords mView, 1, X, Y, VarPtr(bx), VarPtr(by_)
    If Whole Then
        CharAt = -1
        If gtk_text_view_get_iter_at_location(mView, VarPtr(a(0)), bx, by_) <> 0 Then CharAt = gtk_text_iter_get_offset(VarPtr(a(0)))
    Else
        k = gtk_text_view_get_iter_at_position(mView, VarPtr(a(0)), VarPtr(after), bx, by_)
        CharAt = gtk_text_iter_get_offset(VarPtr(a(0)))
        If after > 0 Then CharAt = CharAt + 1
    End If
End Function

Private Function OnSelection(ByVal X As Double, ByVal Y As Double) As Boolean
    Dim a As Long, b As Long, p As Long
    Picked a, b
    If a = b Then Exit Function
    p = CharAt(X, Y, True)
    OnSelection = p >= a And p < b
End Function

' (Nobody may see the text of a password. What is not shown as selected is not dragged.)
Friend Sub OleHeld(ByVal X As Double, ByVal Y As Double, ByRef Held As Variant, ByRef Effects As Long)
    If mSecret <> "" Then Exit Sub
    If mHideSel And GtkFocus <> ObjPtr(Me) Then Exit Sub
    If Not OnSelection(X, Y) Then Exit Sub
    Picked mFirst, mLast
    Held = SelText
    Effects = IIf(mLocked, 1, 3)
End Sub

Friend Sub OleClicked(ByVal X As Double, ByVal Y As Double)
    Dim p As Long
    p = CharAt(X, Y, False)
    If GtkFocus <> ObjPtr(Me) Then TakeFocus
    Pick p, p
End Sub

' The second press of a double click after such a click: GTK has not seen the first one. The word there is selected.
Private Sub PickWord(ByVal X As Double, ByVal Y As Double)
    Dim s As String, a As Long, b As Long
    s = TextNow()
    If mMulti Then s = Replace(s, vbCrLf, vbLf)
    a = UnitsAt(s, CharAt(X, Y, False)) + 1
    b = a
    Do While a > 1
        If Not InWord(s, a - 1) Then Exit Do
        a = a - 1
    Loop
    Do While InWord(s, b): b = b + 1: Loop
    If b > a Then Pick CharactersAt(s, a - 1), CharactersAt(s, b - 1)
End Sub

Private Function InWord(ByVal Text As String, ByVal At As Long) As Boolean
    Dim c As String
    c = Mid$(Text, At, 1)
    If c = "" Then Exit Function
    InWord = UCase$(c) <> LCase$(c) Or (c >= "0" And c <= "9") Or c = "_"
End Function

' Text in the place of the characters from First to Last; it is selected then. One Change.
Private Sub PutIn(ByVal First As Long, ByVal Last As Long, ByVal Text As String, ByVal PickFrom As Long, ByVal PickCount As Long)
    mTyped = False
    mQuiet = True
    If mMulti Then gtk_text_buffer_begin_user_action mBuffer
    Pick First, Last
    Insert Text
    If mMulti Then gtk_text_buffer_end_user_action mBuffer
    Pick PickFrom, PickFrom + PickCount
    mQuiet = False
    mLength = Len(TextNow())
    Altered
    RaiseEvent Change
End Sub

Friend Sub OleTaken()
    PutIn mFirst, mLast, "", mFirst, 0
End Sub

Friend Function OleAutomatic(ByVal D As DataObject, ByVal X As Double, ByVal Y As Double, ByVal Keys As Long, ByVal May As Long, ByVal Drops As Boolean, _
        ByVal SelfDragged As Boolean, ByRef Moved As Boolean) As Long
    Dim n As Long, s As String, g As String, k As Long
    If D.Has(1) And Not mLocked Then OleAutomatic = EffectFor(Keys, May)
    If OleAutomatic = 0 Then GtkHideMark: Exit Function
    n = CharAt(X, Y, False)
    If SelfDragged And n >= mFirst And n <= mLast Then                      ' (on itself)
        If Drops Then OleAutomatic = 0
        GtkHideMark
        Exit Function
    End If
    If Not Drops Then ShowBar n: Exit Function
    GtkHideMark
    If FormOf().MayLeave(Me) Then TakeFocus
    If Widget = 0 Then Exit Function
    If SelfDragged And OleAutomatic = 2 Then
        g = TextNow()
        If mMulti Then g = Replace(g, vbCrLf, vbLf)
        s = PartOf(g, mFirst, mLast): k = mLast - mFirst
        Moved = True
        If n < mFirst Then PutIn n, mLast, s & PartOf(g, n, mFirst), n, k Else PutIn mFirst, n, PartOf(g, mLast, n) & s, n - k, k
        Exit Function
    End If
    s = D.GetData(1)
    If mMax > 0 Then
        k = mMax - Len(TextNow())
        s = Strings.Left$(s, IIf(k > 0, k, 0))
    End If
    g = s
    If mMulti Then g = Replace(s, vbCrLf, vbLf)
    PutIn n, n, s, n, CharactersAt(g, Len(g))
End Function

Private Function PartOf(ByRef Text As String, ByVal First As Long, ByVal Last As Long) As String
    Dim a As Long
    a = UnitsAt(Text, First)
    PartOf = Mid$(Text, a + 1, UnitsAt(Text, Last) - a)
End Function

Private Sub ShowBar(ByVal At As Long)
    Dim a(0 To 9) As LongLong, r(0 To 3) As Long, wx As Long, wy As Long, x As Double, y As Double, k As Long
    If Not mMulti Then MarkEntry Widget, Place, At: Exit Sub
    gtk_text_buffer_get_iter_at_offset mBuffer, VarPtr(a(0)), At
    gtk_text_view_get_iter_location mView, VarPtr(a(0)), VarPtr(r(0))
    gtk_text_view_buffer_to_window_coords mView, 1, r(0), r(1), VarPtr(wx), VarPtr(wy)
    k = gtk_widget_translate_coordinates(mView, Place, wx, wy, VarPtr(x), VarPtr(y))
    GtkShowMark Place, x, y, 1, r(3), False
End Sub

Friend Sub ForgetKeys()
    If mMulti Then gtk_text_view_reset_im_context mView Else gtk_entry_reset_im_context Widget
End Sub

Friend Property Get InkWidget() As LongLong
    If mMulti Then InkWidget = mView Else InkWidget = gtk_editable_get_delegate(Widget)
End Property

Friend Sub TakeCharacter(ByVal Character As Long)
    If mLocked Then Exit Sub
    If Character = 13 Then If mMulti Then Character = 10 Else Exit Sub
    If Character < 32 And Character <> 10 Then Exit Sub
    If Character > 32767 Then Character = Character - 65536
    mTyped = False
    mQuiet = True
    Insert ChrW$(Character)
    mQuiet = False
    Changed
End Sub

' GTK tells twice when a character takes the place of the selected text: first that this went, then that the character came. VB has one Change for it.
Private Sub Changed()
    Dim n As LongLong
    n = Len(TextNow())
    If mTyped And n < mLength Then
        mLength = n
        If mOwed = 0 Then mOwed = TimeStart(ObjPtr(Me), 0, mBlock)
        Exit Sub
    End If
    mLength = n
    DropOwed
    Altered
    RaiseEvent Change
End Sub

Private Sub DropOwed()
    If mOwed <> 0 Then TimeEnds mOwed, mBlock
    mOwed = 0
End Sub

' MaxLength of MultiLine (GtkEntry has one of its own): only what there is room for goes into the buffer; a line end counts two. True: not all of it.
Private Function Shortened(ByVal Iter As LongLong, ByVal Text As LongLong, ByVal Count As Long) As Boolean
    Dim room As Long, s As String, i As Long, n As Long, p As LongLong
    If mMax = 0 Then Exit Function
    room = mMax - Len(TextNow())
    p = g_strndup(Text, Count)
    s = Replace(GtkText(p), vbCrLf, vbLf)
    g_free p
    For i = 1 To Len(s)
        n = 1
        If Mid$(s, i, 1) = vbLf Then n = 2
        If (AscW(Mid$(s, i, 1)) And &HFC00) = &HD800 Then If room < 2 Then Exit For        ' (two that are one character)
        If room < n Then Exit For
        room = room - n
    Next
    If i > Len(s) Then Exit Function
    Shortened = True
    If i > 1 Then gtk_text_buffer_insert mBuffer, Iter, U(Strings.Left$(s, i - 1)), -1
End Function

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    If What = sgChanged Then
        If mQuiet Then mLength = Len(TextNow()) Else Changed
    ElseIf What = sgInsert Then
        If Shortened(A, B, C) Then Signal = 1
    ElseIf What = sgTimer Then
        mOwed = 0                                               ' (it ends with this answer)
        SysFree mBlock
        Altered
        RaiseEvent Change
    Else
        If What = sgKeyDown Then mTyped = (A >= 32 And A < 65280) Or A > 65535
        Signal = ControlSignal(What, A, B, C, X, Y)
        If What <> sgPress Or A <> 1 Or Signal <> 0 Or Widget = 0 Or ShiftIn(C) <> 0 Then Exit Function
        FromPlace X, Y
        If (B And 1) = 0 Then
            If DragsOle Then PickWord X, Y: Signal = 1
        ElseIf OnSelection(X, Y) Then
            ' (GTK would drag it when the mouse moves: in VB the press takes the selection away)
            OleClicked X, Y
        End If
    End If
End Function

Public Property Get Text() As String
Attribute Text.VB_UserMemId = 0
    Ready
    Text = TextNow()
End Property

Public Property Let Text(ByVal NewText As String)
    Ready
    If Widget = 0 Then mText = NewText: Exit Property
    If mMax > 0 Then NewText = Strings.Left$(NewText, mMax)
    If NewText = TextNow() Then Exit Property
    mQuiet = True                                               ' (GTK tells twice: the old text went, the new one came)
    PutAll NewText
    mQuiet = False
    Altered
    RaiseEvent Change
End Property

Public Property Get SelStart() As LongLong
    Dim a As Long, b As Long
    Ready
    Picked a, b
    SelStart = ToUnits(TextNow(), a)
End Property

Public Property Let SelStart(ByVal NewStart As LongLong)
    Dim s As String, p As Long
    Ready
    If NewStart < 0 Then RaiseNumber 380
    If Widget = 0 Then Exit Property
    s = TextNow()
    If NewStart > Len(s) Then NewStart = Len(s)
    p = ToPlace(s, NewStart)
    Pick p, p
End Property

Public Property Get SelLength() As LongLong
    Dim a As Long, b As Long, s As String
    Ready
    Picked a, b
    If b > a Then s = TextNow(): SelLength = ToUnits(s, b) - ToUnits(s, a)
End Property

Public Property Let SelLength(ByVal NewLength As LongLong)
    Dim s As String, a As Long, b As Long, p As LongLong
    Ready
    If NewLength < 0 Then RaiseNumber 380
    If Widget = 0 Then Exit Property
    Picked a, b
    s = TextNow()
    p = ToUnits(s, a) + NewLength
    If p > Len(s) Then p = Len(s)
    Pick a, ToPlace(s, p)
End Property

Public Property Get SelText() As String
    Ready
    SelText = Mid$(TextNow(), SelStart + 1, SelLength)
End Property

Public Property Let SelText(ByVal NewText As String)
    Ready
    If Widget = 0 Then Exit Property
    If mMax > 0 Then NewText = Strings.Left$(NewText, mMax - Len(TextNow()) + SelLength)
    If NewText = "" And SelLength = 0 Then Exit Property
    mQuiet = True
    Insert NewText
    mQuiet = False
    Altered
    RaiseEvent Change
End Property

Public Property Get Alignment() As Integer
    Ready
    Alignment = mAlign
End Property

Public Property Let Alignment(ByVal NewAlignment As Integer)
    Ready
    If NewAlignment < 0 Or NewAlignment > 2 Then RaiseNumber 380
    mAlign = NewAlignment
    PutLook
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mBorder
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mBorder = NewStyle
    If Widget <> 0 Then If mMulti Then gtk_scrolled_window_set_has_frame Widget, mBorder Else gtk_entry_set_has_frame Widget, mBorder
End Property

Public Property Get MultiLine() As Boolean
    Ready
    MultiLine = mMulti
End Property

Friend Property Let MultiLine(ByVal NewMulti As Boolean)
    mMulti = NewMulti
End Property

Public Property Get ScrollBars() As Integer
    Ready
    ScrollBars = mBars
End Property

Friend Property Let ScrollBars(ByVal NewBars As Integer)
    mBars = NewBars
End Property

Public Property Get HideSelection() As Boolean
    Ready
    HideSelection = mHideSel
End Property

Friend Property Let HideSelection(ByVal NewHide As Boolean)
    mHideSel = NewHide
End Property

Public Property Get Locked() As Boolean
    Ready
    Locked = mLocked
End Property

Public Property Let Locked(ByVal NewLocked As Boolean)
    Ready
    mLocked = NewLocked
    PutLook
End Property

Public Property Get MaxLength() As LongLong
    Ready
    MaxLength = mMax
End Property

Public Property Let MaxLength(ByVal NewLength As LongLong)
    Ready
    If NewLength < 0 Or NewLength > 2147483647 Then RaiseNumber 380
    mMax = NewLength
    If Widget <> 0 And Not mMulti Then gtk_entry_set_max_length Widget, mMax
End Property

Public Property Get PasswordChar() As String
    Ready
    PasswordChar = mSecret
End Property

Public Property Let PasswordChar(ByVal NewChar As String)
    Ready
    If Len(NewChar) > 1 Then RaiseNumber 380
    mSecret = NewChar
    PutLook
End Property
