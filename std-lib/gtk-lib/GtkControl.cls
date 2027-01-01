VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "Index"
' What the controls that GTK draws share. A control is a widget in a cell: the cell has the place and size that the program says, and cuts off what
' the widget draws outside of it, when the theme needs more room than there is.
Option Explicit
Inherits GtkVisual
Hides ScaleMode ScaleLeft ScaleTop ScaleWidth ScaleHeight ScaleX ScaleY Scale CurrentX CurrentY DrawMode DrawStyle DrawWidth FillStyle FillColor
Hides DataSource DataField DataMember DataChanged DataFormat
Hides FontTransparent AutoRedraw HasDC hDC Line Circle PSet Point Cls [@Print] TextWidth TextHeight Picture Image PaintPicture

Public Event Validate(Cancel As Boolean)

Private mForm As LongLong         ' the form's address; 0 when that is gone
Private mBox As LongLong          ' what it stands on: the form's address, or that of a container on it
Private mCell As LongLong
Private mRaw As Boolean           ' its form is setting its first properties: places are twips then, whatever the units
Private mX As Long                ' its place there and its size, in twips
Private mY As Long
Private mW As Long
Private mH As Long
Private mShown As Boolean
Private mTab As Long
Private mStop As Boolean
Private mValidates As Boolean
Private mAsking As Boolean        ' Validate runs
Private mTopic As Long
Private mElement As Long          ' its Index in a control array and 1; 0 when it is in none
Private mByCode As Boolean        ' made by Load or Controls.Add
Private mGone As Boolean          ' and unloaded again
Private mTip As String
Private mDrag As Integer          ' DragMode
Private mDragIcon As StdPicture
Private mOleDrags As Boolean      ' OLEDragMode
Private mPend As Boolean          ' the left button went down on what can be dragged: a drag when the mouse moves, else a click
Private mPendHeld As Variant
Private mPendMay As Long
Private mPendState As LongLong
Private mPendX As Double          ' the place that the press told, and the mouse then
Private mPendY As Double
Private mPendAtX As Double
Private mPendAtY As Double

' ---------------------------------------------------------------- for std-lib

' Made or made again by its form: everything as in a new one.
Friend Sub Attach(ByVal Box As GtkVisual, ByVal ControlName As String)
    mForm = ObjPtr(Box.FormOf())
    mBox = ObjPtr(Box)
    mRaw = True
    OwnName = ControlName
    mX = 0: mY = 0: mW = 0: mH = 0
    mShown = True: mStop = True: mValidates = True: mAsking = False: mTopic = 0: mGone = False: mTip = ""
    mDrag = 0: mOleDrags = False: mPend = False
    Set mDragIcon = Nothing
    Reset
    GtkFormAt(mForm).AddControl Me
    If TakesTab Then mTab = GtkFormAt(mForm).TabCount - 1
End Sub

' Its defaults.
Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
End Sub

' Its properties are set.
Friend Sub Built()
    mRaw = False
    Build
End Sub

Friend Property Get IsRaw() As Boolean
    IsRaw = mRaw
End Property

' Makes its widget.
Friend Sub Build()
End Sub

' NewWidget is what it is; Keys: it can have the focus.
Friend Sub PutWidget(ByVal NewWidget As LongLong, ByVal Keys As Boolean)
    mCell = gtk_box_new(0, 0)
    MakeArea mCell, ObjPtr(Me), sgCell
    gtk_box_append mCell, NewWidget
    Widget = NewWidget
    ToLayer True, True
    If Not mShown Then gtk_widget_set_visible mCell, 0
    If mTip <> "" Then gtk_widget_set_tooltip_text mCell, U(mTip)
    ListenTo NewWidget, Keys
    ShowShared
End Sub

' It stands on the form or container itself, below those that can have the focus (a Label, as in VB6).
Friend Property Get IsLight() As Boolean
End Property

' Its cell goes to the front or the back of those of its kind. First: it comes new, behind those that are there, as in VB6.
Private Sub ToLayer(ByVal Back As Boolean, ByVal First As Boolean)
    Dim box As GtkVisual, rail As LongLong
    If mCell = 0 Then Exit Sub
    Set box = GtkAt(mBox)
    rail = RailOf(box.Area)
    If IsLight Then
        If Back Then gtk_widget_insert_after mCell, box.Area, FloorOf(box.Area) Else gtk_widget_insert_before mCell, box.Area, rail
    Else
        If Back Then gtk_widget_insert_after mCell, box.Area, rail Else gtk_widget_insert_before mCell, box.Area, 0
    End If
End Sub

Friend Sub Orphan()
    mForm = 0
End Sub

' Its form is unloaded: the widgets go with the window, and what the program made is gone.
Friend Sub FormGone()
    GtkMarkGoes mCell
    mPend = False: mPendHeld = Empty
    Widget = 0
    mCell = 0
    GtkDragLeaves ObjPtr(Me)
    If GtkPressed = ObjPtr(Me) Then GtkPressed = 0
    Unbind
    Ended
    If mByCode Then mGone = True
End Sub

' It is unloaded alone, its form stays.
Friend Sub Vanish()
    Dim c As LongLong
    c = mCell
    FormGone
    mGone = True
    If c <> 0 Then gtk_box_remove GtkAt(mBox).Area, c
End Sub

' It has no widget any more: what else it had is freed.
Friend Sub Ended()
End Sub

Friend Sub Ready()
    If mForm = 0 Then FormError 364
    GtkFormAt(mForm).Ready
    If Not mGone Then Exit Sub
    If mElement > 0 Then FormError 340, mElement - 1
    FormError 364
End Sub

Friend Function FormOf() As GtkForm
    Dim f As GtkForm
    Set f = GtkFormAt(mForm)
    If f Is Nothing Then Exit Function
    If f.IsLoaded Then Set FormOf = f
End Function

Friend Property Get FormAddress() As LongLong
    FormAddress = mForm
End Property

Friend Property Get BoxAddress() As LongLong
    BoxAddress = mBox
End Property

Friend Property Get ElementIndex() As Long
    ElementIndex = mElement - 1
End Property

Friend Property Let ElementIndex(ByVal NewIndex As Long)
    mElement = NewIndex + 1
End Property

Friend Property Get ByCode() As Boolean
    ByCode = mByCode
End Property

Friend Property Let ByCode(ByVal NewValue As Boolean)
    mByCode = NewValue
End Property

Friend Property Get IsGone() As Boolean
    IsGone = mGone
End Property

' Its properties become those of Other, the first element of its array, but it is not visible.
Friend Sub CopyFrom(ByVal Other As GtkControl)
    CopyControl Other
End Sub

Friend Sub CopyControl(ByVal Other As GtkControl)
    CopyShared Other
    mX = Other.TwipsLeft: mY = Other.TwipsTop: mW = Other.TwipsWidth: mH = Other.TwipsHeight
    mStop = Other.TabStop: mValidates = Other.CausesValidation: mTopic = Other.WhatsThisHelpID: mTip = Other.ToolTipText
    mDrag = Other.DragMode
    Set mDragIcon = Other.DragPicture
    mOleDrags = (Other.OLEDragMode = 1)
    mShown = False
    If Not Other.Bound Is Nothing Then MakeBound.CopyOf Other.Bound
End Sub

' What Controls.Add gives it.
Friend Sub StartSize()
    StartAs 1200, 480
End Sub

Friend Sub StartAs(ByVal Wide As Long, ByVal High As Long)
    mShown = False
    mW = Wide: mH = High
End Sub

Friend Property Get TwipsLeft() As Long
    TwipsLeft = mX
End Property

Friend Property Get TwipsTop() As Long
    TwipsTop = mY
End Property

Friend Property Get TwipsWidth() As Long
    TwipsWidth = mW
End Property

Friend Property Get TwipsHeight() As Long
    TwipsHeight = mH
End Property

' ---- its place

' The cell gets its place in the area that it stands on.
Friend Sub PutCell()
    Dim a(0 To 3) As Long, n As Long
    If mCell = 0 Or Not mShown Then Exit Sub
    ' (both edges are rounded: controls that touch each other do so on the screen too)
    a(0) = UnitsOf(mX): a(1) = UnitsOf(mY): a(2) = UnitsOf(CDbl(mX) + mW) - a(0): a(3) = UnitsOf(CDbl(mY) + mH) - a(1)
    If a(2) < 1 Then a(2) = 1
    If a(3) < 1 Then a(3) = 1
    gtk_widget_measure mCell, 0, -1, VarPtr(n), 0, 0, 0          ' (GTK wants to be asked before each time)
    gtk_widget_size_allocate mCell, VarPtr(a(0)), -1
End Sub

Friend Sub PutPlaces(ByVal What As GtkSignals, ByVal Wide As Long, ByVal High As Long)
    If What = sgCell Then PutAt Widget, 0, 0, Wide, High
End Sub

Friend Sub PutSize(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
    If W < 0 Or H < 0 Then RaiseNumber 380
    If X = mX And Y = mY And W = mW And H = mH Then Exit Sub
    mX = X: mY = Y: mW = W: mH = H
    If Not mRaw Then PlaceChanged
End Sub

' Its height becomes what it can use.
Friend Sub PutHigh(ByVal H As Long)
    mH = H
End Sub

Friend Property Get Place() As LongLong
    Place = mCell
End Property

Friend Sub PlaceChanged()
    PlaceIsNew
End Sub

' The edge of its form that it keeps to, and its rank among those.
Friend Property Get DockedAt() As Long
End Property

Friend Property Get DockRank() As Long
End Property

Friend Sub Dock(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
    PutSize X, Y, IIf(W < 0, 0, W), IIf(H < 0, 0, H)
End Sub

Friend Sub PlaceIsNew()
    If mCell = 0 Then Exit Sub
    GtkAt(mBox).PlacesChanged
    gtk_widget_queue_allocate mCell
End Sub

' The units of its place: those of what it stands on.
Private Function Around() As Scales
    Set Around = GtkAt(mBox).Units
End Function

' ---- the focus and the keys

Friend Property Get TakesTab() As Boolean
    TakesTab = True
End Property

Friend Property Get TakesFocus() As Boolean
    TakesFocus = TakesTab
End Property

' It uses the Enter key, and the Tab key, itself.
Friend Property Get TakesEnter() As Boolean
End Property

Friend Property Get TakesTabKey() As Boolean
End Property

Friend Property Get OwnTab() As Long
    OwnTab = mTab
End Property

Friend Property Let OwnTab(ByVal NewTab As Long)
    mTab = NewTab
End Property

Friend Property Get StopsTab() As Boolean
    StopsTab = mStop
End Property

Friend Property Get OwnStop() As Boolean
    OwnStop = mStop
End Property

Friend Property Get Validates() As Boolean
    Validates = mValidates
End Property

Friend Property Get IsUnasked() As Boolean
    IsUnasked = Not mAsking
End Property

Friend Function AskValidate() As Boolean
    Dim no As Boolean
    mAsking = True
    RaiseEvent Validate(no)
    mAsking = False
    AskValidate = Not no
End Function

Friend Function CanFocus() As Boolean
    If Widget <> 0 And TakesFocus Then CanFocus = IsOpen()
End Function

' It is shown and enabled, and so is all that it stands on.
Friend Function IsOpen() As Boolean
    If Not mShown Or Not IsOn Then Exit Function
    If mBox = mForm Then IsOpen = True Else IsOpen = GtkControlAt(mBox).IsOpen()
End Function

Friend Sub TakeFocus()
    Dim k As Long
    k = gtk_widget_grab_focus(FocusWidget)
End Sub

Friend Property Get FocusWidget() As LongLong
    FocusWidget = Widget
End Property

Friend Property Get IsDefault() As Boolean
End Property

Friend Property Get IsCancel() As Boolean
End Property

Friend Sub NoDefault()
End Sub

Friend Sub NoCancel()
End Sub

Friend Sub Press()
End Sub

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Signal = ControlSignal(What, A, B, C, X, Y)
End Function

' The picture for the state that a button has.
Friend Sub ShowFace()
End Sub

Friend Property Get DragsSelf() As Boolean
    DragsSelf = mDrag = 1
End Property

Friend Property Get DragPicture() As StdPicture
    Set DragPicture = mDragIcon
End Property

Public Property Get DragMode() As Integer
    Ready
    DragMode = mDrag
End Property

Public Property Let DragMode(ByVal NewMode As Integer)
    Ready
    If NewMode < 0 Or NewMode > 1 Then RaiseNumber 380
    mDrag = NewMode
End Property

Public Property Get DragIcon() As StdPicture
    Ready
    If mDragIcon Is Nothing Then Set mDragIcon = NoPicture()
    Set DragIcon = mDragIcon
End Property

Public Property Set DragIcon(ByVal NewIcon As StdPicture)
    Ready
    Set mDragIcon = IconOrNone(NewIcon)
End Property

Public Property Let DragIcon(ByVal NewIcon As StdPicture)
    Set DragIcon = NewIcon
End Property

' Action 0: give up; 1: it goes with the mouse from now on; 2: it falls where the mouse is.
Public Sub Drag(Optional ByVal Action As Integer = 1)
    Ready
    Select Case Action
    Case 0: GtkDragEnd
    Case 1: GtkDragStart Me, IIf(GtkPressed <> 0, GtkPressed, ObjPtr(Me))
    Case 2: GtkDropHere
    Case Else: RaiseNumber 5
    End Select
End Sub

' ---- OLE drag and drop. What it can be the source or target of without events: 0 nothing, 1 its text, 2 the items of a list, 3 the text part of a ComboBox, 4 a picture

Friend Property Get OleKind() As Long
End Property

Friend Property Get DropsAlone() As Boolean
    DropsAlone = (OleKind = 1 Or OleKind = 4)
End Property

Friend Property Get OlePicture() As StdPicture
End Property

Friend Property Set OlePicture(ByVal NewPicture As StdPicture)
End Property

' What the user can drag at a place on it; Empty: nothing.
Friend Sub OleHeld(ByVal X As Double, ByVal Y As Double, ByRef Held As Variant, ByRef Effects As Long)
    Dim p As StdPicture
    If OleKind <> 4 Then Exit Sub
    Set p = OlePicture
    If p Is Nothing Then Exit Sub
    If p.IsEmpty Then Exit Sub
    If p.Type = vbPicTypeIcon Then Exit Sub
    Set Held = p
    Effects = 3
End Sub

' It was only a click there: what the press would have done.
Friend Sub OleClicked(ByVal X As Double, ByVal Y As Double)
End Sub

' What was dragged from it is somewhere else now.
Friend Sub OleTaken()
    If OleKind = 4 Then Set OlePicture = Nothing
End Sub

' OLEDropMode 2: what would be done with it, or is done.
Friend Function OleAutomatic(ByVal D As DataObject, ByVal X As Double, ByVal Y As Double, ByVal Keys As Long, ByVal May As Long, ByVal Drops As Boolean, _
        ByVal SelfDragged As Boolean, ByRef Moved As Boolean) As Long
    Dim k As Long
    If Not SelfDragged Then k = PictureThere(D)
    If k <> 0 Then OleAutomatic = EffectFor(Keys, May)
    If OleAutomatic = 0 Then GtkHideMark: Exit Function
    If Not Drops Then
        GtkShowMark mCell, 0, 0, gtk_widget_get_width(mCell), gtk_widget_get_height(mCell), True
    Else
        GtkHideMark
        Set OlePicture = D.GetData(k)
    End If
End Function

Private Function Pends(ByVal State As LongLong, ByVal X As Double, ByVal Y As Double) As Boolean
    Dim px As Double, py As Double, on1 As Boolean
    px = X: py = Y
    FromPlace px, py
    mPendHeld = Empty
    OleHeld px, py, mPendHeld, mPendMay
    If IsEmpty(mPendHeld) Then Exit Function
    mPend = True
    mPendX = X: mPendY = Y: mPendState = State
    on1 = OnWidget(Widget, mPendAtX, mPendAtY)
    GtkPressed = ObjPtr(Me)
    Pends = True
End Function

Friend Property Get IsPending() As Boolean
    IsPending = mPend
End Property

' The button went up, and the mouse has not moved.
Friend Sub EndPend()
    Dim x As Double, y As Double
    mPend = False
    mPendHeld = Empty
    PressNow mPendState, mPendX, mPendY
    If Widget = 0 Or GtkCarrying Or GtkDragging <> 0 Then Exit Sub
    x = mPendX: y = mPendY
    FromPlace x, y
    OleClicked x, y
End Sub

Friend Sub TakePend(ByRef Held As Variant, ByRef May As Long)
    If IsObject(mPendHeld) Then Set Held = mPendHeld Else Held = mPendHeld
    May = mPendMay
    mPendHeld = Empty
End Sub

Private Sub PendMoves()
    Dim x As Double, y As Double, on1 As Boolean, r As Long
    on1 = OnWidget(Widget, x, y)
    If Abs(x - mPendAtX) < 4 And Abs(y - mPendAtY) < 4 Then Exit Sub
    mPend = False
    r = ComCall(GtkOleProc, -1, 2, ObjPtr(Me))
End Sub

' 1: what it holds can be dragged away with the left mouse button.
Public Property Get OLEDragMode() As Integer
    Ready
    OLEDragMode = -CLng(mOleDrags)
End Property

Public Property Let OLEDragMode(ByVal NewMode As Integer)
    Ready
    If NewMode < 0 Or NewMode > 1 Then RaiseNumber 380
    mOleDrags = (NewMode = 1)
    If mOleDrags Then GtkOleProc = AddressOf GtkOleWork
End Property

Friend Property Get DragsOle() As Boolean
    DragsOle = mOleDrags
End Property

Friend Property Get Cell() As LongLong
    Cell = mCell
End Property

Friend Function ControlSignal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Dim old As GtkControl
    Select Case What
    Case sgState
        ShowFace
    Case sgFocus
        GtkFormAt(mForm).FocusedAt = ObjPtr(Me)
        If GtkFocus = ObjPtr(Me) Or GtkActive <> mForm Then Exit Function            ' (the form tells it when it becomes the active one)
        Set old = GtkControlAt(GtkFocus)
        GtkFocus = ObjPtr(Me)
        ForgetTyping
        If Not old Is Nothing Then old.RaiseLostFocus
        If Widget <> 0 And GtkFocus = ObjPtr(Me) Then RaiseGotFocus
    Case sgBlur
        ' (LostFocus comes when another one has it, as the form keeps its control while another program is used)
    Case Else
        If mPend Then
            Select Case What
            Case sgRelease: If A = 1 Then EndPend
            Case sgMove, sgDragMove: PendMoves: ControlSignal = 1: Exit Function
            Case sgPress: mPend = False
            End Select
        ElseIf What = sgPress And A = 1 And mOleDrags Then
            If (B And 1) = 1 And mDrag = 0 And GtkDragging = 0 Then If Pends(C, X, Y) Then GtkCarried = 0: ControlSignal = 1: Exit Function
        End If
        ControlSignal = SharedSignal(What, A, B, C, X, Y)
    End Select
End Function

Friend Sub EnabledChanged()
    If mCell = 0 Then Exit Sub
    If Not IsOn Then LeaveFocus
    gtk_widget_set_sensitive mCell, -CLng(IsOn)
    ShowFace
End Sub

' It cannot keep the focus: the next control gets it.
Private Sub LeaveFocus()
    Dim f As GtkForm
    Set f = FormOf()
    If f Is Nothing Then Exit Sub
    If f.FocusedAt <> ObjPtr(Me) Then Exit Sub
    f.FocusAfter Me
End Sub

' ---------------------------------------------------------------- the members

Public Property Get Parent() As Object
    Ready
    Set Parent = GtkFormAt(mForm)
End Property

Public Property Get Container() As Object
    Ready
    Set Container = GtkAt(mBox)
End Property

Public Property Set Container(ByVal NewBox As Object)
    Dim v As GtkVisual, at As LongLong
    Ready
    If NewBox Is Nothing Then FormError 425
    If Not TypeOf NewBox Is GtkVisual Then FormError 425
    Set v = NewBox
    v.Ready
    at = ObjPtr(v)
    If at = mBox Then Exit Property
    If Not v.IsContainer Or ObjPtr(v.FormOf()) <> mForm Then FormError 425
    Do While at <> mForm
        If at = ObjPtr(Me) Then FormError 425
        at = GtkControlAt(at).BoxAddress
    Loop
    If mCell <> 0 Then at = g_object_ref_sink(mCell): gtk_box_remove GtkAt(mBox).Area, mCell
    mBox = ObjPtr(v)
    If mCell <> 0 Then ToLayer False, False: g_object_unref mCell: PlaceChanged
End Property

Public Property Get Index() As Integer
    Ready
    If mElement = 0 Then FormError 343
    Index = mElement - 1
End Property

Public Property Get Left() As Single
    Ready
    Left = Around.PlaceX(mX)
End Property

Public Property Let Left(ByVal NewLeft As Single)
    Ready
    If mRaw Then PutSize NewLeft, mY, mW, mH Else PutSize Around.TwipsX(NewLeft), mY, mW, mH
End Property

Public Property Get Top() As Single
    Ready
    Top = Around.PlaceY(mY)
End Property

Public Property Let Top(ByVal NewTop As Single)
    Ready
    If mRaw Then PutSize mX, NewTop, mW, mH Else PutSize mX, Around.TwipsY(NewTop), mW, mH
End Property

Public Property Get Width() As Single
    Ready
    Width = Around.LengthX(mW)
End Property

Public Property Let Width(ByVal NewWidth As Single)
    Ready
    If mRaw Then PutSize mX, mY, NewWidth, mH Else PutSize mX, mY, Around.TwipsWide(NewWidth), mH
End Property

Public Property Get Height() As Single
    Ready
    Height = Around.LengthY(mH)
End Property

Public Property Let Height(ByVal NewHeight As Single)
    Ready
    If mRaw Then PutSize mX, mY, mW, NewHeight Else PutSize mX, mY, mW, Around.TwipsHigh(NewHeight)
End Property

Public Sub Move(ByVal Left As Single, Optional Top As Variant, Optional Width As Variant, Optional Height As Variant)
    Dim s As Scales, x As Long, y As Long, w As Long, h As Long
    Ready
    Set s = Around
    x = s.TwipsX(Left): y = mY: w = mW: h = mH
    If Not IsMissing(Top) Then y = s.TwipsY(CSng(Top))
    If Not IsMissing(Width) Then w = s.TwipsWide(CSng(Width))
    If Not IsMissing(Height) Then h = s.TwipsHigh(CSng(Height))
    PutSize x, y, w, h
End Sub

Friend Sub ShownChanged()
End Sub

Friend Property Let OwnShown(ByVal NewValue As Boolean)
    mShown = NewValue
End Property

Friend Property Get OwnShown() As Boolean
    OwnShown = mShown
End Property

Public Property Get Visible() As Boolean
    Ready
    Visible = mShown
End Property

Public Property Let Visible(ByVal NewVisible As Boolean)
    Ready
    If NewVisible = mShown Then Exit Property
    mShown = NewVisible
    ShownChanged
    If mCell = 0 Then Exit Property
    If Not mShown Then LeaveFocus
    gtk_widget_set_visible mCell, -CLng(mShown)
    PlaceChanged
End Property

Public Property Get TabIndex() As Long
    Ready
    TabIndex = mTab
End Property

Public Property Let TabIndex(ByVal NewIndex As Long)
    Ready
    If NewIndex < 0 Then RaiseNumber 380
    If GtkFormAt(mForm).IsMaking Then mTab = NewIndex Else GtkFormAt(mForm).RenumberTabs ObjPtr(Me), NewIndex
End Property

Public Property Get TabStop() As Boolean
    Ready
    TabStop = mStop
End Property

Public Property Let TabStop(ByVal NewStop As Boolean)
    Ready
    mStop = NewStop
End Property

Public Property Get CausesValidation() As Boolean
    Ready
    CausesValidation = mValidates
End Property

Public Property Let CausesValidation(ByVal NewValue As Boolean)
    Ready
    mValidates = NewValue
End Property

Public Property Get ToolTipText() As String
    Ready
    ToolTipText = mTip
End Property

Public Property Let ToolTipText(ByVal NewText As String)
    Ready
    mTip = NewText
    If mCell <> 0 Then If mTip = "" Then gtk_widget_set_tooltip_text mCell, 0 Else gtk_widget_set_tooltip_text mCell, U(mTip)
End Property

Public Property Get WhatsThisHelpID() As Long
    Ready
    WhatsThisHelpID = mTopic
End Property

Public Property Let WhatsThisHelpID(ByVal NewId As Long)
    Ready
    mTopic = NewId
End Property

Public Sub SetFocus()
    Dim f As GtkForm
    Ready
    Set f = GtkFormAt(mForm)
    If Not CanFocus() Or Not f.Visible Then RaiseNumber 5
    If GtkActive <> mForm Then f.ComeForward
    If f.MayLeave(Me) Then TakeFocus
End Sub

Public Sub ZOrder(Optional Position As Variant)
    Dim p As Long
    Ready
    If Not IsMissing(Position) Then p = Position
    If p < 0 Or p > 1 Then RaiseNumber 5
    ToLayer p = 1, False
End Sub

Public Sub Refresh()
    Ready
    If HasPainter Then Painter.PaintNow
    If Widget <> 0 Then gtk_widget_queue_draw Widget
End Sub
