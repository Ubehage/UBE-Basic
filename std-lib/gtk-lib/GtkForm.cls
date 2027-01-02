VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "ControlBox MaxButton MinButton Moveable ShowInTaskbar StartUpPosition"
Attribute VB_Ext_KEY = "Unread", "ClientHeight ClientLeft ClientTop ClientWidth"
Attribute VB_Ext_KEY = "Carried members", "ShowHere ShowFor Block"
' A form that GTK draws (compiler/DESIGN.md "Controls drawn by GTK"); only controls of GTK stand on it. A form module extends it as it does Form:
' the compiler writes @props and @make from the header of the .frm.
Option Explicit
Inherits GtkVisual
Hides DataSource DataField DataMember DataChanged DataFormat

Public Event Load()
Public Event Unload(Cancel As Integer)
Public Event QueryUnload(Cancel As Integer, UnloadMode As Integer)
Public Event Resize()
Public Event Paint()
Public Event Activate()
Public Event Deactivate()

Private mState As Long            ' 0 not loaded, 1 being made, 2 loaded, 3 being unloaded
Private mList As Collection       ' the controls, in the order of the .frm; they stay as long as the form object
Private mArrays As Collection
Private mMade As Long             ' how many controls with a TabIndex this load has made
Private mBox As LongLong          ' what the window holds: the menu bar and the area below it
Private mArea As LongLong
Private mTitle As String
Private mFirstX As Long           ' ClientLeft and the others, in twips
Private mFirstY As Long
Private mFirstW As Long           ' (the client area, without the menu bar)
Private mFirstH As Long
Private mBorder As Long
Private mBoxed As Boolean         ' ControlBox
Private mMin As Boolean
Private mMax As Boolean
Private mBar As Boolean
Private mStart As Long
Private mPlaced As Boolean        ' it has a place that the program gave it
Private mWinState As Long
Private mPreview As Boolean
Private mShown As Boolean
Private mTold As Boolean          ' it has been shown since it was loaded
Private mShowFirst As Boolean
Private mBusy As Long             ' above 0 in Resize: error 365 for Unload
Private mSeenW As Long            ' the area at the last Resize, in units
Private mSeenH As Long
Private mModal As Boolean
Private mModalWas As LongLong
Private mOthers As Collection     ' the forms of the other set that wait while it is shown modally
Private mHolds As Long            ' how many forms and boxes it waits for
Private mFocused As LongLong      ' the control that has the focus, or gets it with the form
Private mScales As Scales
Private mIcon As StdPicture
Private mIcons(0 To 1) As LongLong ' what GtkSys made of it
Private mMenus As GtkMenuBar      ' or Nothing
Private mTakes As Boolean         ' something of it has an OLEDropMode
Private mTurn As LongLong         ' the newest word of GTK about who has the focus (IsOldFocus)
Private mDocks As Long            ' how many controls have been aligned
Private mDocking As Boolean

Private Sub Class_Initialize()
    If ProjectCarried Then RootBegins ObjPtr(Me)
    Set mList = New Collection
    Set mArrays = New Collection
End Sub

Private Sub Class_Terminate()
    Dim c As GtkControl, a As GtkControlArray
    If mState = 2 Then TearDown
    If ProjectCarried Then RootEnds ObjPtr(Me)
    For Each c In mList
        c.Orphan
    Next
    For Each a In mArrays
        a.Orphan
    Next
End Sub

' ---------------------------------------------------------------- what a form module has of its own

Friend Sub [@props]()
End Sub

Friend Sub [@make]()
End Sub

Friend Function [@new](ByVal Name As String) As GtkControl
End Function

' ---------------------------------------------------------------- loading

Friend Sub Ready()
    If mState = 0 Then LoadNow
End Sub

Friend Property Get IsMaking() As Boolean
    IsMaking = (mState = 1)
End Property

Friend Property Get IsLoaded() As Boolean
    IsLoaded = (mState <> 0)
End Property

Friend Property Get IsContainer() As Boolean
    IsContainer = True
End Property

Friend Property Get Area() As LongLong
    Area = mArea
End Property

Friend Property Get Units() As Scales
    Set Units = mScales
End Property

Friend Function FormOf() As GtkForm
    If mState <> 0 Then Set FormOf = Me
End Function

Friend Function InkPart() As String
    InkPart = "-"
End Function

Friend Property Get StyledWidget() As LongLong
    StyledWidget = mBox
End Property

Friend Property Get Handle() As LongLong
    If Widget <> 0 Then Handle = GtkSys.WindowHandle(Widget)
End Property

Private Sub LoadNow()
    Dim n As Long, what As String, from As String
    GtkReady
    GuiStart
    If ProjectCarried Then MemLongLong(ObjPtr(Me) + OBJ_HOME) = HomeNumber
    mState = 1
    Reset
    On Error GoTo failed
    [@props]
    MakeWindow
    GtkForms.Put Me
    If ProjectCarried Then CountGtk ObjPtr(Me), True
    [@make]
    If Not mMenus Is Nothing Then mMenus.Fill
    DockAll
    StartPainter
    RenumberTabs 0, -1
    ShowDefaults
    On Error GoTo 0
    mState = 2
    RaiseEvent Load
    If mState = 2 And mShowFirst Then ShowNow
    Exit Sub
failed:
    n = Err.Number: what = Err.Description: from = Err.Source
    TearDown
    Err.Raise n, from, what
End Sub

Private Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    mMade = 0: mTitle = "": mBorder = 2: mBoxed = True: mMin = True: mMax = True: mBar = True
    mFirstX = 0: mFirstY = 0: mFirstW = 4800: mFirstH = 3600
    mStart = 0: mPlaced = False: mWinState = 0: mPreview = False
    mShown = False: mTold = False: mShowFirst = False: mBusy = 0
    mModal = False: mHolds = 0: mFocused = 0: mSeenW = -1: mSeenH = -1
    mTakes = False
    Set mScales = New Scales
    Set mIcon = Nothing
    Set mMenus = Nothing
End Sub

Private Sub MakeWindow()
    Dim w As LongLong
    w = gtk_window_new()
    mBox = gtk_box_new(1, 0)
    mArea = gtk_box_new(0, 0)
    gtk_widget_add_css_class mArea, U("ube")
    gtk_widget_set_vexpand mArea, 1
    MakeArea mArea, ObjPtr(Me), sgPlaces, True
    gtk_box_append mBox, mArea
    gtk_window_set_child w, mBox
    Widget = w
    FormIs w, ObjPtr(Me)
    PutTitle
    gtk_window_set_resizable w, IIf(mBorder = 2 Or mBorder = 5, 1, 0)
    gtk_window_set_decorated w, IIf(mBorder = 0, 0, 1)
    mScales.SetArea mFirstW, mFirstH
    PutSize
    Listen w, "close-request", ObjPtr(Me), sgClose, 6
    Listen w, "notify::is-active", ObjPtr(Me), sgActive, 1
    Listen w, "notify::focus-widget", ObjPtr(Me), sgKeysMoved, 1
    ListenTo mArea, False
    ShowShared
End Sub

' Things can be dropped on it or something of it from now on.
Friend Sub TakesDrops()
    If mTakes Then Exit Sub
    mTakes = True
    DropsNow
End Sub

' (GTK would take a text into any text box, which VB does not.)
Private Sub DropsNow()
    Dim r As Long
    If Handle = 0 Then Exit Sub
    If mTakes Then r = ComCall(GtkOleProc, -1, 1, Handle) Else GtkSys.NoDrops Handle
End Sub

Private Sub PutTitle()
    If Widget <> 0 Then gtk_window_set_title Widget, U(mTitle & "")
End Sub

' The window gets the size that its client area is to have.
Private Sub PutSize()
    If Widget <> 0 Then gtk_window_set_default_size Widget, UnitsOf(mFirstW), UnitsOf(mFirstH) + BarHeight()
    If Widget <> 0 And mBorder <> 2 And mBorder <> 5 Then gtk_widget_set_size_request mArea, UnitsOf(mFirstW), UnitsOf(mFirstH)
    If mShown And mTold Then GtkSys.PutExtent Handle, UnitsOf(mFirstW) * WindowScale(Widget), (UnitsOf(mFirstH) + BarHeight()) * WindowScale(Widget)
End Sub

Private Function BarHeight() As Long
    If Not mMenus Is Nothing Then BarHeight = mMenus.Height
End Function

Friend Property Get BoxWidget() As LongLong
    BoxWidget = mBox
End Property

Friend Property Get Menus() As GtkMenuBar
    Set Menus = mMenus
End Property

' The same; made when there is none.
Friend Function BarNow() As GtkMenuBar
    If mMenus Is Nothing Then Set mMenus = New GtkMenuBar: mMenus.Start ObjPtr(Me)
    Set BarNow = mMenus
End Function

' Screen.MousePointer is another one.
Friend Sub PutPointers()
    Dim c As GtkControl
    If Widget = 0 Then Exit Sub
    PutPointer
    For Each c In mList
        c.PutPointer
    Next
End Sub

' The Paint events that waited for a lock come now (GtkPainter.PaintIt).
Friend Sub PaintLate()
    Dim c As GtkControl
    If HasPainter Then Painter.PaintLate
    For Each c In mList
        If c.HasPainter Then c.Painter.PaintLate
    Next
End Sub

' The theme is another one, or GTK's font, or (Sized) a twip has another number of units: the program's sizes in twips stay.
Friend Sub Restyle(ByVal Sized As Boolean)
    Dim c As GtkControl
    If Widget = 0 Then Exit Sub
    If Sized And gtk_window_is_maximized(Widget) = 0 Then
        mSeenW = UnitsOf(mFirstW): mSeenH = UnitsOf(mFirstH)               ' (no Resize)
        PutSize
    End If
    GtkHold True
    RestyleShared Sized
    If Sized And HasPainter Then Painter.Sized
    For Each c In mList
        c.Restyle Sized
        If Sized Then c.PutCell
    Next
    GtkHold False
End Sub

' The menus are closed.
Friend Sub KeysBack()
    If mFocused <> 0 Then GtkControlAt(mFocused).TakeFocus
End Sub

' The menu bar has another height now.
Friend Sub BarChanged()
    If mState = 1 Or Not mTold Then PutSize
End Sub

' ---------------------------------------------------------------- unloading

Friend Function AskUnload(ByVal Mode As Integer) As Boolean
    Dim no As Integer
    If mState <> 2 Then AskUnload = True: Exit Function
    mState = 3
    RaiseEvent QueryUnload(no, Mode)
    mState = 2
    AskUnload = (no = 0)
End Function

Friend Sub UnloadNow(ByVal Mode As Integer)
    If mState = 0 Or mState = 3 Then Exit Sub
    If mState = 1 Or mBusy > 0 Then FormError 365
    If AskUnload(Mode) Then UnloadAsked
End Sub

Friend Sub UnloadAsked()
    Dim no As Integer
    If mState <> 2 Then Exit Sub
    mState = 3
    If ProjectCarried Then CarryLeaves 1
    RaiseEvent Unload(no)
    If ProjectCarried Then CarryLeaves -1
    If no <> 0 Then mState = 2: Exit Sub
    TearDown
End Sub

Friend Sub TearDown()
    Dim w As LongLong, i As Long, c As GtkControl, kept() As GtkControl, rows() As GtkMenuRow
    w = Widget
    ReDim kept(0 To mList.Count)
    If Not mMenus Is Nothing Then mMenus.KeepRows rows: mMenus.Finish
    If mShown Then CountShown -1
    mShown = False
    EndModal
    PressGone ObjPtr(Me)
    If GtkActive = ObjPtr(Me) Then GtkActive = 0
    If GtkLast = ObjPtr(Me) Then GtkLast = 0
    LeftEnds ObjPtr(Me)
    GtkDragLeaves ObjPtr(Me)
    For i = mList.Count To 1 Step -1
        Set c = mList.At(i)
        If GtkFocus = ObjPtr(c) Then GtkFocus = 0
        c.FormGone
        ' (GTK still tells them things while the window goes)
        If c.ByCode Then
            Set kept(i) = c: mList.TakeOut i
            If ProjectCarried Then CarryOff ObjPtr(c)
        End If
    Next
    Set mMenus = Nothing
    Widget = 0: mArea = 0: mBox = 0
    mState = 0: mFocused = 0
    For i = 1 To GtkForms.Count
        If GtkForms.At(i) Is Me Then
            If ProjectCarried Then CountGtk ObjPtr(Me), False
            GtkForms.TakeOut i
            Exit For
        End If
    Next
    If w <> 0 Then FormLeaves w: gtk_window_destroy w
    GtkSys.DropIcons mIcons
    ' (what GTK told before that comes to nobody)
    PurgeFor ObjPtr(Me)
    For Each c In mList: PurgeFor ObjPtr(c): Next
    For i = 1 To UBound(kept)
        If Not kept(i) Is Nothing Then PurgeFor ObjPtr(kept(i))
    Next
    If ProjectCarried Then
        StopsFor ObjPtr(Me), 0, False
        CarryFree ObjPtr(Me)
    End If
End Sub

' ---------------------------------------------------------------- showing

Private Sub CountShown(ByVal More As Long)
    Dim n As Long
    VisibleForms = VisibleForms + More
    If ProjectCarried Then n = AtomicAdd(ShownForms, More)
End Sub

Friend Sub ShowNow()
    Dim h As LongLong
    If mShown Then Exit Sub
    If (GtkModal <> 0 Or ModalForm <> 0) And Not mModal Then FormError 401
    mShown = True
    CountShown 1
    gtk_widget_realize Widget
    GtkCatch Widget
    h = Handle
    If mBorder <> 0 Then GtkSys.PutBoxes h, IIf(mBoxed, 1, 0) Or IIf(mMin And mBorder <= 2, 2, 0) Or IIf(mMax And mBorder <= 2, 4, 0), mBar And mBorder < 4
    DropsNow
    GtkSys.PutBar Widget, mBar And mBorder < 4
    GtkSys.PutIcons Widget, h, Icon, mIcons
    If Not mTold Then PutSize
    If mWinState = 1 Then gtk_window_minimize Widget
    If mWinState = 2 Then gtk_window_maximize Widget
    FirstPlace
    If mPlaced Then GtkSys.PutPlace h, ToPixels(mFirstX), ToPixels(mFirstY)
    If Not mTold Then FocusFirst
    ComesLast                                                     ' (Screen knows it at once, as in VB6)
    gtk_window_present Widget
    If mWinState <> 1 Then GtkSys.ComesFront h
    If mPlaced Then GtkSys.PutPlace h, ToPixels(mFirstX), ToPixels(mFirstY)
    If Not mTold Then
        mTold = True
        AreaIs UnitsOf(mFirstW), UnitsOf(mFirstH)
    End If
    If mWinState = 1 Or Widget = 0 Then Exit Sub
    ' Activate and GotFocus come from the loop, as those of the other forms
    GtkSys.WaitShown h
End Sub

' It is the active form now, or the next one to be it.
Private Sub ComesLast()
    If GtkLast <> 0 And GtkLast <> ObjPtr(Me) Then GtkFormAt(GtkLast).CloseLists Nothing
    GtkLast = ObjPtr(Me)
    If ProjectCarried Then GtkInFront GtkLast
End Sub

' Where its window will be: StartUpPosition, or ClientLeft and ClientTop less its frame.
Private Sub FirstPlace()
    Dim r(0 To 3) As Long, o(0 To 3) As Long, w As Long, high As Long, f As GtkForm
    If mTold Or mPlaced Then Exit Sub
    If mStart = 1 Or mStart = 2 Then
        GtkSys.ScreenOf o
        Set f = FrontForm()
        If mStart = 1 And Not f Is Nothing Then GtkSys.WindowPlace f.Handle, o
        w = UnitsOf(mFirstW) * WindowScale(Widget): high = (UnitsOf(mFirstH) + BarHeight()) * WindowScale(Widget)
        mFirstX = ToTwips((o(0) + o(2) - w) \ 2): mFirstY = ToTwips((o(1) + o(3) - high) \ 2)
        mPlaced = True
    ElseIf mStart = 0 Then
        GtkSys.WindowFrameGuess mBorder, r
        mFirstX = mFirstX - ToTwips(r(0)): mFirstY = mFirstY - ToTwips(r(1))
        mPlaced = True
    End If
End Sub

Private Sub HideNow()
    If Not mShown Then Exit Sub
    ReadPlace
    mShown = False
    CountShown -1
    EndModal
    gtk_widget_set_visible Widget, 0
End Sub

Private Sub ReadPlace()
    Dim r(0 To 3) As Long
    If Not mShown Then Exit Sub
    If GtkSys.WindowPlace(Handle, r) Then mFirstX = ToTwips(r(0)): mFirstY = ToTwips(r(1)): mPlaced = True
End Sub

' Its area has this size now, in units: Resize.
Private Sub AreaIs(ByVal Wide As Long, ByVal High As Long)
    Dim c As GtkControl
    If Wide = mSeenW And High = mSeenH Then Exit Sub
    mSeenW = Wide: mSeenH = High
    If mState <> 2 Or Not mTold Then Exit Sub
    If Wide <> UnitsOf(mFirstW) Then mFirstW = TwipsOf(Wide)
    If High <> UnitsOf(mFirstH) Then mFirstH = TwipsOf(High)
    mScales.SetArea mFirstW, mFirstH
    If HasPainter Then Painter.Sized
    mBusy = mBusy + 1
    RaiseEvent Resize
    mBusy = mBusy - 1
    DockAll
    For Each c In mList
        If c.BoxAddress = ObjPtr(Me) Then c.AreaChanged
    Next
End Sub

Friend Sub AreaPixels(ByRef Wide As Long, ByRef High As Long)
    Wide = UnitsOf(mFirstW) * GtkScale(): High = UnitsOf(mFirstH) * GtkScale()
End Sub

Friend Property Get WantsPaint() As Boolean
    If [@Handled]("GtkForm", "Paint") Then WantsPaint = True
End Property

Friend Sub RaisePaint()
    mBusy = mBusy + 1
    RaiseEvent Paint
    mBusy = mBusy - 1
End Sub

' The controls that keep to an edge get their places: first those at the top and the bottom, in the order in which they were aligned.
Friend Sub DockAll()
    Dim c As GtkControl, x1 As Long, y1 As Long, x2 As Long, y2 As Long, pass As Long, order() As LongLong, n As Long, i As Long
    If mDocking Or Widget = 0 Then Exit Sub
    ReDim order(0 To mList.Count)
    For Each c In mList
        If c.BoxAddress = ObjPtr(Me) And c.DockedAt <> 0 Then
            i = n
            Do While i > 0
                If GtkControlAt(order(i - 1)).DockRank <= c.DockRank Then Exit Do
                order(i) = order(i - 1)
                i = i - 1
            Loop
            order(i) = ObjPtr(c)
            n = n + 1
        End If
    Next
    If n = 0 Then Exit Sub
    mDocking = True
    x2 = mFirstW: y2 = mFirstH
    For pass = 1 To 2
        For i = 0 To n - 1
            Set c = GtkControlAt(order(i))
            Select Case c.DockedAt
            Case 1
                If pass = 1 Then c.Dock x1, y1, x2 - x1, c.TwipsHeight: If c.OwnShown Then y1 = y1 + c.TwipsHeight
            Case 2
                If pass = 1 Then c.Dock x1, y2 - c.TwipsHeight, x2 - x1, c.TwipsHeight: If c.OwnShown Then y2 = y2 - c.TwipsHeight
            Case 3
                If pass = 2 Then c.Dock x1, y1, c.TwipsWidth, y2 - y1: If c.OwnShown Then x1 = x1 + c.TwipsWidth
            Case 4
                If pass = 2 Then c.Dock x2 - c.TwipsWidth, y1, c.TwipsWidth, y2 - y1: If c.OwnShown Then x2 = x2 - c.TwipsWidth
            End Select
        Next
    Next
    mDocking = False
End Sub

Friend Function NextDock() As Long
    mDocks = mDocks + 1
    NextDock = mDocks
End Function

' ---- modal forms, and boxes that all wait for

' Soft: its window stays enabled, as a box looks after that.
Friend Sub Hold(ByVal IsOn As Boolean, Optional ByVal Soft As Boolean)
    If IsOn Then mHolds = mHolds + 1 Else If mHolds > 0 Then mHolds = mHolds - 1
    If Widget = 0 Then Exit Sub
    gtk_widget_set_can_target Widget, IIf(mHolds = 0, 1, 0)
    If Not Soft Then GtkSys.HoldWindow Handle, mHolds > 0
End Sub

' It waits for the modal form at Modal, which another thread has, or no longer.
Friend Sub Block(ByVal Modal As LongLong, ByVal Waits As Boolean)
    Hold Waits
End Sub

Friend Property Get ModalBefore() As LongLong
    ModalBefore = mModalWas
End Property

Friend Property Let ModalBefore(ByVal NewForm As LongLong)
    mModalWas = NewForm
End Property

Friend Property Get IsHeld() As Boolean
    IsHeld = mHolds > 0
End Property

Friend Property Get CanBeUsed() As Boolean
    CanBeUsed = mShown And mHolds = 0
End Property

Friend Sub ComeForward()
    If Widget = 0 Then Exit Sub
    If CanBeUsed Then ComesLast
    GtkSys.ComesFront Handle
    gtk_window_present Widget
End Sub

Private Sub StartModal()
    Dim f As GtkForm
    mModalWas = GtkModal
    GtkModal = ObjPtr(Me)
    mModal = True
    Set f = FrontForm()
    If f Is Me Then Set f = Nothing
    If Not f Is Nothing Then gtk_window_set_transient_for Widget, f.Widget
    For Each f In GtkForms
        If Not f Is Me Then f.Hold True
    Next
    Set mOthers = FormsWait()
End Sub

Private Sub EndModal()
    Dim f As GtkForm, n As LongLong
    If Not mModal Then Exit Sub
    mModal = False
    ' (it need not be the newest: see Form.EndModal)
    If GtkModal = ObjPtr(Me) Then
        GtkModal = mModalWas
    Else
        Set f = GtkFormAt(GtkModal)
        Do Until f Is Nothing
            If f.ModalBefore = ObjPtr(Me) Then f.ModalBefore = mModalWas: Exit Do
            Set f = GtkFormAt(f.ModalBefore)
        Loop
    End If
    FormsGo mOthers
    Set mOthers = Nothing
    For Each f In GtkForms
        If Not f Is Me Then f.Hold False
    Next
    If Widget <> 0 Then gtk_window_set_transient_for Widget, 0
    If ProjectCarried Then
        n = ModalStops(ObjPtr(Me), 0)
        If n <> 0 Then
            Set f = GtkFormAt(n)
            ObjRelease n
            If f.IsLoaded Then f.Block ObjPtr(Me), False
            Set f = Nothing
        End If
        WordDue ObjPtr(Me)
    End If
End Sub

' ---------------------------------------------------------------- the controls

Friend Property Get Items() As Collection
    Set Items = mList
End Property

Friend Sub AddControl(ByVal Box As GtkControl)
    Dim c As GtkControl
    If Box.TakesTab Then mMade = mMade + 1
    If ProjectCarried Then CarryOn ObjPtr(Box), ObjPtr(Me), HomeNumber
    For Each c In mList
        If c Is Box Then Exit Sub
    Next
    mList.Put Box
End Sub

Friend Sub DropControl(ByVal Box As GtkControl)
    Dim c As GtkControl, i As Long
    For Each c In mList
        If c.BoxAddress = ObjPtr(Box) Then FormError 365
    Next
    If mFocused = ObjPtr(Box) Then mFocused = 0
    Box.Vanish
    For i = 1 To mList.Count
        If mList.At(i) Is Box Then mList.TakeOut i: Exit For
    Next
    If ProjectCarried Then CarryOff ObjPtr(Box)
    RenumberTabs 0, -1
    ShowDefaults
End Sub

Friend Sub AddArray(ByVal NewOne As GtkControlArray)
    mArrays.Put NewOne
End Sub

Friend Function ArrayNamed(ByVal Name As String) As GtkControlArray
    Dim a As GtkControlArray
    For Each a In mArrays
        If StrComp(a.OwnName, Name, vbTextCompare) = 0 Then Set ArrayNamed = a: Exit Function
    Next
End Function

Friend Function ControlNamed(ByVal Name As String) As GtkControl
    Dim c As GtkControl
    For Each c In mList
        If c.ElementIndex < 0 Then If StrComp(c.OwnName, Name, vbTextCompare) = 0 Then Set ControlNamed = c: Exit Function
    Next
End Function

Friend Function TabCount() As Long
    Dim c As GtkControl, n As Long
    If mState = 1 Then TabCount = mMade: Exit Function
    For Each c In mList
        If c.TakesTab Then n = n + 1
    Next
    TabCount = n
End Function

' The controls' addresses in the order of TabIndex; returns how many.
Private Function InTabOrder(List() As LongLong) As Long
    Dim c As GtkControl, n As Long, i As Long
    ReDim List(0 To mList.Count)
    For Each c In mList
        If c.TakesTab Then
            i = n
            Do While i > 0
                If GtkControlAt(List(i - 1)).OwnTab <= c.OwnTab Then Exit Do
                List(i) = List(i - 1)
                i = i - 1
            Loop
            List(i) = ObjPtr(c)
            n = n + 1
        End If
    Next
    InTabOrder = n
End Function

' TabIndex counts from 0 without gaps; the control at Moved goes to place NewIndex.
Friend Sub RenumberTabs(ByVal Moved As LongLong, ByVal NewIndex As Long)
    Dim all() As LongLong, n As Long, i As Long, k As Long
    n = InTabOrder(all)
    If NewIndex >= n Then NewIndex = n - 1
    For i = 0 To n - 1
        If all(i) <> Moved Then
            If k = NewIndex Then k = k + 1
            GtkControlAt(all(i)).OwnTab = k
            k = k + 1
        End If
    Next
    If Moved <> 0 Then GtkControlAt(Moved).OwnTab = NewIndex
End Sub

' The next control after From (0: the first one) that Tab goes to; Back: the one before.
Private Function NextStop(ByVal From As LongLong, ByVal Back As Boolean, ByVal AnyStop As Boolean) As GtkControl
    Dim all() As LongLong, n As Long, i As Long, k As Long, at As Long, c As GtkControl
    n = InTabOrder(all)
    at = -1
    If Back Then at = n
    For i = 0 To n - 1
        If all(i) = From Then at = i
    Next
    For k = 1 To n
        If Back Then at = at - 1 Else at = at + 1
        If at < 0 Then at = n - 1
        If at >= n Then at = 0
        Set c = GtkControlAt(all(at))
        If (c.StopsTab Or AnyStop) And c.CanFocus() Then Set NextStop = c: Exit Function
    Next
End Function

Private Sub FocusFirst()
    Dim c As GtkControl
    If mFocused <> 0 Then Exit Sub
    Set c = NextStop(0, False, False)
    If c Is Nothing Then Set c = NextStop(0, False, True)
    If Not c Is Nothing Then c.TakeFocus
End Sub

' The control after From gets the focus: a Label's letter.
Friend Sub FocusAfter(ByVal From As GtkControl)
    Dim c As GtkControl
    Set c = NextStop(ObjPtr(From), False, True)
    If Not c Is Nothing Then If MayLeave(c) Then c.TakeFocus
End Sub

Friend Property Get FocusedAt() As LongLong
    FocusedAt = mFocused
End Property

Friend Property Let FocusedAt(ByVal NewAddress As LongLong)
    mFocused = NewAddress
End Property

' GTK tells at once what a call that is waited for does to the focus; what comes of others waits in the queue, and then a newer one may have been told already.
Friend Function IsOldFocus(ByVal Turn As LongLong) As Boolean
    If Turn < mTurn Then IsOldFocus = True Else mTurn = Turn
End Function

' The focus goes to NewOne, or to another form: an open list of the control that has it closes before that, as GTK would leave it open and give it all keys.
Friend Sub CloseLists(ByVal NewOne As GtkControl)
    If mFocused <> 0 And mFocused <> ObjPtr(NewOne) And Widget <> 0 Then GtkControlAt(mFocused).CloseList
End Sub

' The user wants the focus to go to NewOne: Validate of the control that has it agrees.
Friend Function MayLeave(ByVal NewOne As GtkControl) As Boolean
    Dim c As GtkControl
    MayLeave = True
    If mFocused = 0 Or mFocused = ObjPtr(NewOne) Then Exit Function
    If Not NewOne.Validates Then Exit Function
    Set c = GtkControlAt(mFocused)
    If Not c.IsUnasked Then Exit Function
    MayLeave = c.AskValidate()
End Function

' The mouse goes down on V: a click on another control; Validate may keep the focus where it is.
Friend Function MayPress(ByVal V As GtkVisual) As Boolean
    Dim c As GtkControl
    MayPress = True
    If mFocused = 0 Then Exit Function
    If Not TypeOf V Is GtkControl Then Exit Function
    Set c = GtkControlAt(ObjPtr(V))
    If c.TakesFocus Then MayPress = MayLeave(c)
End Function

' The buttons that Enter and Esc press.
Friend Function DefaultButton() As GtkControl
    Dim c As GtkControl
    For Each c In mList
        If c.IsDefault Then Set DefaultButton = c: Exit Function
    Next
End Function

Friend Function CancelButton() As GtkControl
    Dim c As GtkControl
    For Each c In mList
        If c.IsCancel Then Set CancelButton = c: Exit Function
    Next
End Function

Friend Sub ShowDefaults()
    Dim c As GtkControl
    If Widget = 0 Then Exit Sub
    Set c = DefaultButton()
    If c Is Nothing Then gtk_window_set_default_widget Widget, 0 Else gtk_window_set_default_widget Widget, c.Widget
End Sub

' A key before the control with the focus gets it: 1: nobody else is to have it.
Private Function PressMenu(ByVal Key As Long, ByVal Shift As Long) As Boolean
    Dim b As GtkMenuBar                                           ' (its Click may unload the form)
    Set b = mMenus
    PressMenu = b.Shortcut(Key, Shift)
End Function

Private Function FormKey(ByVal Symbol As Long, ByVal Code As Long, ByVal State As Long) As Boolean
    Dim s As Integer, c As GtkControl, was As GtkControl
    If GtkCarrying Then
        If Symbol = &HFF1B& Then GtkEscaped = True: GtkSys.EscapeDrag
        FormKey = True
        Exit Function
    End If
    If mHolds > 0 Then FormKey = True: Exit Function
    s = ShiftIn(State)
    If Not mMenus Is Nothing Then If mMenus.IsOpen Then Exit Function
    Set was = GtkControlAt(mFocused)
    If Not was Is Nothing Then If was.Composing Then Exit Function
    ' (Alt and a letter: GTK looks for it only in the list, as long as that is open)
    If (s And 4) <> 0 And Symbol < &HFE00& And Not was Is Nothing Then If was.HasOpenList Then was.CloseList: was.TakeFocus: GtkToWindow = True
    Select Case Symbol
    Case &HFF09&, &HFE20&                                         ' Tab
        If (s And 6) <> 0 Then
            If (s And 2) = 0 Or was Is Nothing Then Exit Function
            If Not was.TakesTabKey Then Exit Function
        ElseIf Not was Is Nothing Then
            If was.TakesTabKey Then Exit Function
        End If
        Set c = NextStop(mFocused, (s And 1) <> 0, False)
        FormKey = True
        If c Is Nothing Then
            If was Is Nothing Then KeyGoes Symbol, Code, State             ' (a key of the form then)
            Exit Function
        End If
        If MayLeave(c) Then gtk_window_set_focus_visible Widget, 1: c.TakeFocus
    Case &HFF0D&, &HFF8D&                                         ' Enter
        If s <> 0 Then Exit Function
        If Not was Is Nothing Then If was.TakesEnter Or was.HasOpenList Then Exit Function
        Set c = DefaultButton()
        If c Is Nothing Then Exit Function
        FormKey = True
        If c.CanFocus() Then c.Press                              ' (no Validate: the focus stays where it is)
    Case &HFF1B&
        If s <> 0 Then Exit Function
        If Not was Is Nothing Then If was.HasOpenList Then Exit Function
        Set c = CancelButton()
        If c Is Nothing Then Exit Function
        FormKey = True
        If c.CanFocus() Then c.Press
    Case Else
        If Not mMenus Is Nothing Then FormKey = PressMenu(KeyCodeOf(Symbol, Code), s)
    End Select
End Function

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Signal = FormSignal(What, A, B, C, X, Y)
End Function

Friend Function FormSignal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Dim f As GtkForm, v As GtkVisual, m As GtkMenuBar
    Select Case What
    Case sgMenuOpens, sgMenuCloses, sgMenusStale
        Set m = mMenus
        If What = sgMenuOpens Then m.Opening A, C <> 0 Else If What = sgMenuCloses Then m.Closing A Else m.Flush
    Case sgKeysMoved
        If Not mMenus Is Nothing Then mMenus.KeysMoved gtk_window_get_focus(Widget)
    Case sgSized
        If mState = 2 And mTold Then AreaIs A, B
    Case sgClose
        FormSignal = 1
        If mHolds = 0 Then UnloadNow vbFormControlMenu
    Case sgActive
        If gtk_window_is_active(Widget) = 0 Then Exit Function
        ComesLast
        If GtkActive = ObjPtr(Me) Then Exit Function
        Set f = GtkFormAt(GtkActive)
        GtkActive = ObjPtr(Me)
        If Not f Is Nothing Then f.RaiseDeactivate
        If Widget <> 0 Then RaiseEvent Activate
        If Widget <> 0 And GtkActive = ObjPtr(Me) Then If mFocused <> 0 Then GtkControlAt(mFocused).Signal sgFocus, 0, 0, 0, 0, 0
    Case sgLeft
        LeftFree
        If GtkLast <> 0 Or GtkActive <> ObjPtr(Me) Then Exit Function
        CloseLists Nothing
        GtkActive = 0
        Set v = GtkAt(GtkFocus)
        GtkFocus = 0
        If Not v Is Nothing Then v.RaiseLostFocus
        RaiseDeactivate
    Case sgFormKey
        ' (without a control that has the focus the keys are the form's own)
        If FormKey(A, B, C) Then FormSignal = 1 Else If mFocused = 0 And Widget <> 0 Then If KeyGoes(A, B, C) Then FormSignal = 1
    Case sgKeyUp
        If mFocused = 0 Then RaiseKeyUp KeyCodeOf(A, B), ShiftIn(C)
    Case Else
        FormSignal = SharedSignal(What, A, B, C, X, Y)
    End Select
End Function

Friend Property Get ClicksItself() As Boolean
    ClicksItself = True
End Property

Friend Sub RaiseDeactivate()
    If mState <> 0 Then RaiseEvent Deactivate
End Sub

Friend Sub EnabledChanged()
    If mBox <> 0 Then gtk_widget_set_sensitive mBox, -CLng(IsOn)
End Sub

Private Sub PutState()
    If Not mShown Then Exit Sub
    Select Case mWinState
    Case 0: gtk_window_unminimize Widget: gtk_window_unmaximize Widget
    Case 1: gtk_window_minimize Widget
    Case 2: gtk_window_maximize Widget
    End Select
End Sub

' ---------------------------------------------------------------- the members

Public Sub Show(Optional Modal As Variant, Optional OwnerForm As Variant)
    Dim how As Long
    If Not IsMissing(Modal) Then how = Modal
    If how < 0 Or how > 1 Then RaiseNumber 5
    If ProjectCarried Then
        ' (this itself is not carried: see ShowAway)
        If how = 1 Then If ShowAway(OwnerForm) Then Exit Sub
        ShowHere how = 1, OwnerForm
        Exit Sub
    End If
    ShowOn how = 1, OwnerForm
    If how = 0 Then Exit Sub
    Do While mModal
        NextMessage
    Loop
End Sub

' As in Form.
Friend Sub ShowHere(ByVal isModal As Boolean, OwnerForm As Variant)
    Dim used(0 To USE_TOP) As LongLong
    ShowOn isModal, OwnerForm
    If Not isModal Then Exit Sub
    UseLoop VarPtr(used(0)), ObjPtr(Me)
    Do While mModal
        NextMessage
    Loop
    FormUsed VarPtr(used(0))
End Sub

Private Function ShowAway(OwnerForm As Variant) As Boolean
    Dim w(0 To WORD_TOP) As LongLong, n As LongLong
    Do
        n = AtomicAdd(MemLongLong(ObjPtr(Me) + OBJ_HOME), 0)
        If n <= 1 Or n = HomeNumber Then Exit Function
        If ShowFor(VarPtr(w(0)), ThreadBlock, CarryLevel(), OwnerForm) Then Exit Do       ' (else it was given up in between)
    Loop
    ShowAway = True
    WaitWhile VarPtr(w(0)) + WORD_GIVEN, 0, -1, WAIT_WORD, VarPtr(w(0))
End Function

Friend Function ShowFor(ByVal Word As LongLong, ByVal Block As LongLong, ByVal Level As LongLong, OwnerForm As Variant) As Boolean
    If Block = ThreadBlock Then Exit Function
    WordAsked Word, ObjPtr(Me), Block, Level
    On Error GoTo failed
    ShowOn True, OwnerForm
    ShowFor = True
    Exit Function
failed:
    WordGone Word
    Err.Raise Err.Number, Err.Source, Err.Description
End Function

Private Sub ShowOn(ByVal isModal As Boolean, OwnerForm As Variant)
    Ready
    If mState = 0 Then FormError 364               ' (Load unloaded it)
    If Not isModal Then
        If mShown Then ComeForward Else ShowNow
        If Not IsMissing(OwnerForm) And Widget <> 0 Then PutOwner OwnerForm
        Exit Sub
    End If
    If mShown Then FormError 400
    StartModal
    If Not IsMissing(OwnerForm) Then PutOwner OwnerForm
    If ProjectCarried Then If Not IsMissing(OwnerForm) Then HoldOwner OwnerForm
    ShowNow
End Sub

' The owner cannot be used either, when it is another thread's.
Private Sub HoldOwner(ByVal Owner As Object)
    Dim f As GtkForm, n As LongLong
    If Owner Is Nothing Then Exit Sub
    If Not TypeOf Owner Is GtkForm Then Exit Sub
    Set f = Owner
    f.Ready
    If MemLongLong(ObjPtr(f) + OBJ_HOME) = HomeNumber Then Exit Sub
    f.Block ObjPtr(Me), True
    n = ModalStops(ObjPtr(Me), ObjPtr(f))
End Sub

Private Sub PutOwner(ByVal Owner As Object)
    If Owner Is Nothing Then Exit Sub
    If Not TypeOf Owner Is GtkForm Then Exit Sub
    If Not Owner Is Me Then gtk_window_set_transient_for Widget, GtkFormAt(ObjPtr(Owner)).Widget
End Sub

' DefaultMenu: the item that is shown bold.
Public Sub PopupMenu(ByVal Menu As Object, Optional Flags As Variant, Optional X As Variant, Optional Y As Variant, Optional DefaultMenu As Variant)
    Dim p(0 To 1) As Double, k As Long, b As GtkMenuBar, m As GtkMenu, d As GtkMenu, s As LongLong, a As Double, c As Double
    Ready
    If Menu Is Nothing Then FormError 427
    If Not TypeOf Menu Is GtkMenu Then FormError 427
    If Not IsMissing(DefaultMenu) Then
        If Not TypeOf DefaultMenu Is GtkMenu Then FormError 427
        Set d = DefaultMenu
    End If
    Set m = Menu
    m.Ready
    If Not IsMissing(Flags) Then k = Flags
    If mShown Then
        s = gtk_native_get_surface(Widget)
        gdk_surface_get_device_position s, gdk_seat_get_pointer(gdk_display_get_default_seat(gdk_display_get_default())), VarPtr(p(0)), VarPtr(p(1)), 0
        gtk_native_get_surface_transform Widget, VarPtr(a), VarPtr(c)
        s = gtk_widget_translate_coordinates(Widget, mArea, p(0) - a, p(1) - c, VarPtr(p(0)), VarPtr(p(1)))
    End If
    If Not IsMissing(X) Then p(0) = UnitsOf(mScales.TwipsX(CSng(X)))
    If Not IsMissing(Y) Then p(1) = UnitsOf(mScales.TwipsY(CSng(Y)))
    If Not mShown Then Exit Sub
    Set b = GtkFormAt(m.FormAddress).Menus
    If m.FormAddress <> ObjPtr(Me) Then RaiseNumber 5
    b.OpenPopup m, k, p(0), p(1), d
End Sub

Public Sub Hide()
    Ready
    HideNow
End Sub

Public Property Get Visible() As Boolean
    Ready
    Visible = mShown
End Property

Public Property Let Visible(ByVal NewVisible As Boolean)
    If mState = 1 Then mShowFirst = NewVisible: Exit Property
    Ready
    If NewVisible Then ShowNow Else HideNow
End Property

Public Property Get Caption() As String
    Ready
    Caption = mTitle
End Property

Public Property Let Caption(ByVal NewCaption As String)
    Ready
    mTitle = NewCaption
    PutTitle
End Property

Public Property Get Controls() As Object
    Dim l As GtkControlList
    Ready
    Set l = New GtkControlList
    l.Start ObjPtr(Me)
    Set Controls = l
End Property

Public Property Get ActiveControl() As Object
    Ready
    Set ActiveControl = GtkControlAt(mFocused)
End Property

Public Property Get hWnd() As LongPtr
    Ready
    If Handle = 0 Then gtk_widget_realize Widget: GtkCatch Widget: DropsNow
    hWnd = Handle
End Property

Public Property Let ClientLeft(ByVal V As Long)
    mFirstX = V
End Property

Public Property Let ClientTop(ByVal V As Long)
    mFirstY = V
End Property

Public Property Let ClientWidth(ByVal V As Long)
    mFirstW = V
End Property

Public Property Let ClientHeight(ByVal V As Long)
    mFirstH = V
End Property

' Without a frame of its own yet: what the system's usually takes.
Private Sub FrameNow(F() As Long)
    GtkSys.WindowFrameGuess mBorder, F
    If mShown Then GtkSys.WindowFrame Handle, F
End Sub

Public Property Get Left() As Single
    Ready
    FirstPlace
    ReadPlace
    Left = mFirstX
End Property

Public Property Let Left(ByVal NewLeft As Single)
    Move NewLeft
End Property

Public Property Get Top() As Single
    Ready
    FirstPlace
    ReadPlace
    Top = mFirstY
End Property

Public Property Let Top(ByVal NewTop As Single)
    Ready
    Move Left, NewTop
End Property

Public Property Get Width() As Single
    Dim f(0 To 3) As Long
    Ready
    FrameNow f
    Width = mFirstW + ToTwips(f(0) + f(2))
End Property

Public Property Let Width(ByVal NewWidth As Single)
    Ready
    Move Left, , NewWidth
End Property

Public Property Get Height() As Single
    Dim f(0 To 3) As Long
    Ready
    FrameNow f
    Height = mFirstH + ToTwips(f(1) + f(3)) + TwipsOf(BarHeight())
End Property

Public Property Let Height(ByVal NewHeight As Single)
    Ready
    Move Left, , , NewHeight
End Property

Public Sub Move(ByVal Left As Single, Optional Top As Variant, Optional Width As Variant, Optional Height As Variant)
    Dim f(0 To 3) As Long, sized As Boolean
    Ready
    FirstPlace
    ReadPlace
    If Left <> mFirstX Then mFirstX = Left: mPlaced = True
    If Not IsMissing(Top) Then mFirstY = Top: mPlaced = True
    FrameNow f
    If Not IsMissing(Width) Then mFirstW = Width - ToTwips(f(0) + f(2)): sized = True
    If Not IsMissing(Height) Then mFirstH = Height - ToTwips(f(1) + f(3)) - TwipsOf(BarHeight()): sized = True
    If mFirstW < 0 Then mFirstW = 0
    If mFirstH < 0 Then mFirstH = 0
    If mShown And mPlaced Then GtkSys.PutPlace Handle, ToPixels(mFirstX), ToPixels(mFirstY)
    If Not sized Then Exit Sub
    PutSize
    AreaIs UnitsOf(mFirstW), UnitsOf(mFirstH)
End Sub

Public Property Get WindowState() As Integer
    Dim s As Long
    Ready
    If mShown Then
        s = gdk_toplevel_get_state(gtk_native_get_surface(Widget))
        mWinState = IIf((s And 1) <> 0, 1, IIf(gtk_window_is_maximized(Widget) <> 0, 2, 0))
    End If
    WindowState = mWinState
End Property

Public Property Let WindowState(ByVal NewState As Integer)
    Ready
    If NewState < 0 Or NewState > 2 Then RaiseNumber 380
    mWinState = NewState
    PutState
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mBorder
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 5 Then RaiseNumber 380
    mBorder = NewStyle
    If Widget = 0 Then Exit Property
    gtk_window_set_decorated Widget, IIf(mBorder = 0, 0, 1)
    gtk_window_set_resizable Widget, IIf(mBorder = 2 Or mBorder = 5, 1, 0)
End Property

Public Property Get ControlBox() As Boolean
    Ready
    ControlBox = mBoxed
End Property

Public Property Let ControlBox(ByVal NewValue As Boolean)
    mBoxed = NewValue
End Property

Public Property Get MinButton() As Boolean
    Ready
    MinButton = mMin
End Property

Public Property Let MinButton(ByVal NewValue As Boolean)
    mMin = NewValue
End Property

Public Property Get MaxButton() As Boolean
    Ready
    MaxButton = mMax
End Property

Public Property Let MaxButton(ByVal NewValue As Boolean)
    mMax = NewValue
End Property

Public Property Get ShowInTaskbar() As Boolean
    Ready
    ShowInTaskbar = mBar
End Property

Public Property Let ShowInTaskbar(ByVal NewValue As Boolean)
    mBar = NewValue
End Property

Public Property Get StartUpPosition() As Integer
    Ready
    StartUpPosition = mStart
End Property

Public Property Let StartUpPosition(ByVal NewValue As Integer)
    If NewValue < 0 Or NewValue > 3 Then RaiseNumber 380
    mStart = NewValue
End Property

Public Property Get KeyPreview() As Boolean
    Ready
    KeyPreview = mPreview
End Property

Public Property Let KeyPreview(ByVal NewValue As Boolean)
    Ready
    mPreview = NewValue
End Property

Public Property Get Icon() As StdPicture
    Ready
    If mIcon Is Nothing Then
        Set mIcon = New StdPicture
        mIcon.TakeIcon ProgramIcon(), 32
    End If
    Set Icon = mIcon
End Property

Public Property Set Icon(ByVal NewIcon As StdPicture)
    Ready
    Set mIcon = IconOrNone(NewIcon)
    If mShown Then GtkSys.PutIcons Widget, Handle, mIcon, mIcons
End Property

Public Property Let Icon(ByVal NewIcon As StdPicture)
    Set Icon = NewIcon
End Property

Public Sub SetFocus()
    Ready
    If Not mShown Then RaiseNumber 5
    ComeForward
End Sub

Public Sub Refresh()
    Ready
    If HasPainter Then Painter.PaintNow
    gtk_widget_queue_draw Widget
End Sub

Public Sub ZOrder(Optional Position As Variant)
    Ready
    ComeForward
End Sub
