VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Carrier"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' An ActiveX control (compiler/DESIGN.md "ActiveX controls"): the form without a frame that a UserControl stands on when another program has it,
' and all that is between the control and its container. The UserControl holds this form. Its window is a child of the forms' hidden window until
' the container puts it into one of its own. Carriers.bas has the interfaces that the container calls.
Option Explicit
Inherits Form

Private Const TAIL As LongLong = &H46000000000000C0^
Private Const CP_TAIL As LongLong = &H071D3400AA009CB6^
Private Const BARE_TIMER As Long = 32773

Private mBox As VBControlExtender ' what a form would see of the control; the only thing on this one
Private mAt As LongLong           ' the UserControl (it holds this form, so it is not counted here)
Private mReady As Boolean         ' the window is there
Private mSettled As Boolean       ' it had InitProperties or ReadProperties
Private mMisc As Long             ' OLEMISC_
Private mClient As LongLong       ' of the container, counted: IOleClientSite,
Private mControlSite As LongLong  ' IOleControlSite,
Private mAmbient As LongLong      ' its IDispatch for the ambient properties,
Private mPlace As LongLong        ' while the control is active in place: IOleInPlaceSite,
Private mFrame As LongLong        ' IOleInPlaceFrame,
Private mDoc As LongLong          ' IOleInPlaceUIWindow
Private mActing As Boolean        ' it is active: the one that gets the keys
Private mLent As Boolean          ' a property page: a dialog has it in its window
Private mDirty As Boolean
Private mFrozen As Long
Private mKeys As LongLong         ' the table of its letters
Private mView As LongLong         ' the IAdviseSink of IViewObject, and what it wants
Private mViewAspects As Long
Private mViewFlags As Long
Private mSinks(0 To 15) As LongLong        ' of IOleObject.Advise (0 to 7) and of IPropertyNotifySink (8 to 15)
Private mBare As Boolean          ' it is active in place without a window ("Controls without a window"): this one stays hidden. mPlace is an
Private mAtX As Long              ' IOleInPlaceSiteWindowless then, and this its place in the container's window,
Private mAtY As Long
Private mAround As LongLong       ' which is this
Private mHasIt As Boolean         ' the container has the focus for it
Private mWant As LongLong         ' the window here that is to get it then
Private mCaught As LongLong       ' the one that has all of the mouse,
Private mUnder As LongLong        ' and the one that the mouse was on last
Private mShaped As Boolean        ' BackStyle 0, and it has a window in its container ("Controls that let their container show"):
Private mWants As Boolean         ' it is to be painted, and its shape to be found, again;
Private mDrawn As Boolean         ' something was drawn into its picture outside Paint;
Private mShaping As Boolean
Private mPicture As Shadow        ' what it looks like, on a color that nothing else has:
Private mKey As Long              ' this
Private mRects() As Long          ' its shape, 4 Longs for each rectangle
Private mRectCount As Long
Private mRegion As LongLong       ' and as a region in the container (ShapeWindow)
#If Linux Then
Private mKids As String           ' the windows on it that are not drawn into its picture, and their places: these now,
Private mKidsWere As String       ' and these when they were painted last
#End If
Private mShapeCode As Long        ' the message that tells UBE's own container

' ---------------------------------------------------------------- its life

Friend Function Load1(ByVal Box As VBControlExtender, ByVal Misc As Long) As UserControl
    Dim c As UserControl
    Set mBox = Box
    mMisc = Misc
    Ready
    mReady = True
    Set c = mBox.Loosen()
    mAt = ObjPtr(c)
    Set c.CarriedBy = Me
    Set Load1 = c
End Function

Friend Sub [@make]()
    mBox.Attach Me, "Control"
    mBox.Built
End Sub

Friend Sub Enlist()
    Carried = Carried + 1
End Sub

Friend Function Styles() As Long
    Styles = &H46000000                            ' WS_CHILD, WS_CLIPSIBLINGS, WS_CLIPCHILDREN
End Function

Friend Function ExStyles() As Long
End Function

Friend Property Get HasOwnBar() As Boolean
End Property

Friend Sub PutBar(ByVal Bar As LongLong)
End Sub

' The control has ended.
Friend Sub CloseWindow(ByVal Window As LongLong)
    Dim i As Long
    Carried = Carried - 1
    mAt = 0
    Dress
    LookAgain
    LetGo mPlace: LetGo mFrame: LetGo mDoc: LetGo mClient: LetGo mControlSite: LetGo mAmbient: LetGo mView
    For i = 0 To 15: LetGo mSinks(i): Next
    Win32.DestroyWindow Window
End Sub

Private Sub LetGo(ByRef P As LongLong)
    Dim q As LongLong
    q = P
    P = 0
    If q <> 0 Then ObjRelease q
End Sub

' The interface of P, counted, or 0.
Private Function Asked(ByVal P As LongLong, ByVal IidLo As LongLong, ByVal IidHi As LongLong) As LongLong
    Dim g As Guid
    If P = 0 Then Exit Function
    g.Lo = IidLo: g.Hi = IidHi
    If ComCall(P, 0, VarPtr(g), VarPtr(Asked)) < 0 Then Asked = 0
End Function

Private Function Inside() As UserControl
    Set Inside = VisualAt(mAt)
End Function

Friend Property Get IsCarrier() As Boolean
    IsCarrier = True
End Property

Friend Property Get TellsAmbient() As Boolean
    TellsAmbient = mSettled
End Property

Friend Property Get IsFrozen() As Boolean
    IsFrozen = mFrozen > 0
End Property

Friend Sub Freeze(ByVal Wanted As Long)
    If Wanted <> 0 Then mFrozen = mFrozen + 1 Else If mFrozen > 0 Then mFrozen = mFrozen - 1
End Sub

Friend Property Get Misc() As Long
    Misc = mMisc
End Property

' InitProperties (Bag is Nothing) or ReadProperties, and the first Resize. A container that asks for neither gets the first.
Friend Sub Settle(ByVal Bag As PropertyBag)
    If mSettled Then Exit Sub
    mSettled = True
    mBox.TakeBag Bag
    mBox.Settle
    mDirty = False
End Sub

Friend Property Get IsSettled() As Boolean
    IsSettled = mSettled
End Property

Friend Function Written() As PropertyBag
    Set Written = New PropertyBag
    WriteTo Written
End Function

Friend Sub WriteTo(ByVal Bag As PropertyBag)
    Settle Nothing
    Inside().RaiseWrite Bag
End Sub

Friend Property Get IsDirty() As Boolean
    IsDirty = mDirty
End Property

Friend Property Let IsDirty(ByVal NewDirty As Boolean)
    mDirty = NewDirty
End Property

' ---------------------------------------------------------------- the container

Friend Property Get Client() As LongLong
    Client = mClient
End Property

Friend Sub TakeClient(ByVal Site As LongLong)
    If Site = 0 Then LeavePlace
    LetGo mClient: LetGo mControlSite: LetGo mAmbient
    If Site = 0 Then Exit Sub
    ObjAddRef Site
    mClient = Site
    mControlSite = Asked(Site, &H101ABAB4B196B289^, CP_TAIL)
    mAmbient = Asked(Site, &H20400^, TAIL)
    ReadLooks -1
End Sub

' An ambient property of the container.
Friend Function Told(ByVal Id As Long, ByVal Otherwise As Variant) As Variant
    Dim v(0 To 2) As LongLong, none(0 To 2) As LongLong, g As Guid, a As Variant
    If IsObject(Otherwise) Then Set Told = Otherwise Else Told = Otherwise
    If mAmbient = 0 Then Exit Function
    If ComCall(mAmbient, 6, Id, VarPtr(g), SysTextLcid(), 2, VarPtr(none(0)), VarPtr(v(0)), 0, 0) < 0 Then Exit Function
    On Error GoTo Other
    ValueIn VarPtr(a), VarPtr(v(0))
    ValueDrop VarPtr(v(0))
    If IsObject(a) Then
        If Not a Is Nothing Then Set Told = a
    ElseIf IsEmpty(a) Then
    ElseIf VarType(Otherwise) = vbBoolean Then
        Told = CBool(a)
    ElseIf VarType(Otherwise) = vbString Then
        Told = CStr(a)
    ElseIf IsNumeric(a) Then
        Told = CLng(a)
    End If
Other:
End Function

' The colors and the font of the container become those of this form: Ambient reads them there. Id: which one, -1: all. True: it was one of them.
Private Function ReadLooks(ByVal Id As Long) As Boolean
    Dim v As Variant, o As Object, f As StdFont
    On Error Resume Next
    ReadLooks = (Id = -701 Or Id = -703 Or Id = -704)
    If Id = -1 Or Id = -701 Then v = Told(-701, OwnBack): If v <> OwnBack Then BackColor = v
    If Id = -1 Or Id = -704 Then v = Told(-704, OwnFore): If v <> OwnFore Then ForeColor = v
    If Id <> -1 And Id <> -703 Then Exit Function
    Set o = Told(-703, Nothing)
    If o Is Nothing Then Exit Function
    If Not TypeOf o Is StdFont Then Exit Function   ' (FarLooks.LookIn has made one of the container's)
    Set f = o
    If f.Name <> Font.Name Or f.Size <> Font.Size Or f.Bold <> Font.Bold Or f.Italic <> Font.Italic Or f.Underline <> Font.Underline Then Set Font = f
End Function

' The ambient property Id is another one now; -1: more than one.
Friend Sub AmbientIs(ByVal Id As Long)
    Dim s As String
    If ReadLooks(Id) Then Exit Sub                 ' (the control has heard of it from the form)
    Select Case Id
    Case -1
    Case -702: s = "DisplayName"
    Case -705: s = "LocaleID"
    Case -706: s = "MessageReflect"
    Case -707: s = "ScaleUnits"
    Case -708: s = "TextAlign"
    Case -709: s = "UserMode"
    Case -710: s = "UIDead"
    Case -711: s = "ShowGrabHandles"
    Case -712: s = "ShowHatching"
    Case -713: s = "DisplayAsDefault"
    Case -714: s = "SupportsMnemonics"
    Case -726: s = "Palette"
    Case -732: s = "RightToLeft"
    Case Else: Exit Sub
    End Select
    If mSettled Then mBox.AmbientChanged s
End Sub

Private Function Given(ByVal P As LongLong) As Object
    Dim v As Variant, w(0 To 2) As LongLong
    If P = 0 Then Exit Function
    w(0) = 9: w(1) = P
    ValueIn VarPtr(v), VarPtr(w(0))
    ObjRelease P
    Set Given = v
End Function

Friend Function FarExtender() As Object
    Dim p As LongLong
    If mControlSite = 0 Then Exit Function
    If ComCall(mControlSite, 5, VarPtr(p)) >= 0 Then Set FarExtender = Given(p)
End Function

' What the container calls itself: its IDispatch, or else the Parent of its extender.
Friend Function FarParent() As Object
    Dim p As LongLong, o As Object
    If mClient = 0 Then FormError 398
    If ComCall(mClient, 5, VarPtr(p)) >= 0 And p <> 0 Then
        Set FarParent = Given(Asked(p, &H20400^, TAIL))
        ObjRelease p
        If Not FarParent Is Nothing Then Exit Function
    End If
    On Error GoTo None
    Set o = FarExtender()
    If Not o Is Nothing Then Set FarParent = o.Parent: Exit Function
None:
    FormError 398
End Function

' ---------------------------------------------------------------- who wants to hear of it

' First 0: of IOleObject.Advise, 8: IPropertyNotifySink. The number that ends it, 0: there is no more room.
Friend Function AddSink(ByVal First As Long, ByVal Sink As LongLong) As Long
    Dim i As Long
    For i = First To First + 7
        If mSinks(i) = 0 Then ObjAddRef Sink: mSinks(i) = Sink: AddSink = i - First + 1: Exit Function
    Next
End Function

Friend Function DropSink(ByVal First As Long, ByVal Number As Long) As Boolean
    If Number < 1 Or Number > 8 Then Exit Function
    If mSinks(First + Number - 1) = 0 Then Exit Function
    LetGo mSinks(First + Number - 1)
    DropSink = True
End Function

Friend Sub WatchView(ByVal Aspects As Long, ByVal Flags As Long, ByVal Sink As LongLong)
    LetGo mView
    mViewAspects = Aspects: mViewFlags = Flags
    If Sink <> 0 Then ObjAddRef Sink: mView = Sink
    If (Flags And 2) <> 0 Then ViewIs              ' ADVF_PRIMEFIRST
End Sub

Friend Function ViewWatcher(ByRef Aspects As Long, ByRef Flags As Long) As LongLong
    Aspects = mViewAspects: Flags = mViewFlags
    ViewWatcher = mView
End Function

' It looks different, for a container that draws it itself.
Private Sub ViewIs()
    Dim p As LongLong, k As Long
    If mView = 0 Then Exit Sub
    p = mView
    ObjAddRef p
    If (mViewFlags And 4) <> 0 Then LetGo mView    ' ADVF_ONLYONCE
    k = ComCall(p, 4, 1, -1)
    ObjRelease p
End Sub

' Of IAdviseSink: 6 OnSave, 7 OnClose.
Friend Sub TellSinks(ByVal Slot As Long)
    Dim i As Long, k As Long
    For i = 0 To 7
        If mSinks(i) <> 0 Then k = ComCall(mSinks(i), Slot)
    Next
End Sub

Friend Sub HasChanged(ByVal Name As String)
    Dim i As Long, id As Long, k As Long
    If mSettled Then mDirty = True
    For i = 8 To 15
        If mSinks(i) <> 0 Then
            If id = 0 Then id = MemberNumber(mAt, Name)
            k = ComCall(mSinks(i), 3, id)
        End If
    Next
    ViewIs
End Sub

Friend Function MayChange(ByVal Name As String) As Boolean
    Dim i As Long
    MayChange = True
    For i = 8 To 15
        If mSinks(i) <> 0 Then If ComCall(mSinks(i), 4, MemberNumber(mAt, Name)) = 1 Then MayChange = False: Exit Function
    Next
End Function

Friend Sub KeysChanged()
    Dim k As Long
    If mControlSite <> 0 And mReady Then k = ComCall(mControlSite, 3)
End Sub

' ---------------------------------------------------------------- its size and place, in pixels

Friend Property Get PixelsWide() As Long
    PixelsWide = ToPixels(mBox.TwipsWidth)
End Property

Friend Property Get PixelsHigh() As Long
    PixelsHigh = ToPixels(mBox.TwipsHeight)
End Property

Friend Sub TakeSize(ByVal Wide As Long, ByVal High As Long)
    If Wide < 0 Or High < 0 Then Exit Sub
    If Wide = PixelsWide And High = PixelsHigh Then Exit Sub
    mBox.PutSize 0, 0, ToTwips(Wide), ToTwips(High)
    Win32.SetWindowPos Handle, 0, 0, 0, Wide, High, 22                    ' SWP_NOMOVE, SWP_NOZORDER, SWP_NOACTIVATE
End Sub

' The control has given itself another size.
Friend Sub InsideSized(ByVal Wide As Long, ByVal High As Long)
    Dim r(0 To 3) As Long, k As Long
    Win32.SetWindowPos Handle, 0, 0, 0, ToPixels(Wide), ToPixels(High), 22
    If mPlace = 0 Then ViewIs: Exit Sub
    If mBare Then
        r(0) = mAtX: r(1) = mAtY
    Else
        Win32.GetWindowRect Handle, VarPtr(r(0))
        Win32.ScreenToClient Win32.GetParent(Handle), VarPtr(r(0))
    End If
    r(2) = r(0) + ToPixels(Wide): r(3) = r(1) + ToPixels(High)
    k = ComCall(mPlace, 14, VarPtr(r(0)))
End Sub

' At: a RECT in the window of the container.
Friend Sub TakePlace(ByVal At As LongLong)
    Dim x As Long, y As Long
    If At = 0 Then Exit Sub
    x = MemLong(At): y = MemLong(At + 4)
    TakeSize MemLong(At + 8) - x, MemLong(At + 12) - y
    If mBare Then mAtX = x: mAtY = y: Follow: Exit Sub
    Win32.SetWindowPos Handle, 0, x, y, MemLong(At + 8) - x, MemLong(At + 12) - y, 20
End Sub

' ---------------------------------------------------------------- it is a property page (Ports.bas)

' Into the window Window of a dialog, at the RECT Place; ShowIn makes it seen.
Friend Sub PutInto(ByVal Window As LongLong, ByVal Place As LongLong)
    mLent = True
    Win32.SetParent Handle, Window
    TakePlace Place
End Sub

' Tab gives it the focus: its first control, or with Shift its last. False: it has the focus already, or nothing in it takes that.
Friend Function TabIn() As Boolean
    If HasIt(FocusNow()) Or Not mBox.CanFocus() Then Exit Function
    mBox.Enter Win32.GetKeyState(16) < 0
    TabIn = HasIt(FocusNow())
End Function

Friend Sub PutAway()
    If Handle = 0 Then Exit Sub
    mBox.Disappear
    Win32.ShowWindow Handle, 0
    Win32.SetParent Handle, MainWindow
    mLent = False
End Sub

Friend Sub ShowIn(ByVal How As Long)
    If How = 0 Then mBox.Disappear: Win32.ShowWindow Handle, 0: Exit Sub
    If Not WasShown Then TellControls Else mBox.Appear
    Win32.ShowWindow Handle, How
End Sub

' The container is to show the control's property pages. Not 0: it does not.
Friend Function ShowPages(ByVal Window As LongLong) As Long
    ShowPages = &H80004001
    If mControlSite <> 0 Then ShowPages = ComCall(mControlSite, 9)
End Function

' ---------------------------------------------------------------- active in place, and active

Friend Property Get InPlace() As Boolean
    InPlace = (mPlace <> 0)
End Property

' It gets a window in the container; Acts: and the keys. An error of COM, or 0.
Friend Function GoPlace(ByVal Acts As Boolean, Optional ByVal ByTab As Boolean) As Long
    Dim p As LongLong, h As LongLong, pos(0 To 3) As Long, clip(0 To 3) As Long, info(0 To 3) As LongLong, k As Long, seen As Boolean, q As LongLong
    If mPlace = 0 Then
        Settle Nothing
        p = Asked(mClient, &H119^, TAIL)
        If p = 0 Then GoPlace = &H80004005: Exit Function
        If ComCall(p, 5) <> 0 Then ObjRelease p: GoPlace = &H80004005: Exit Function
        If Inside().MayBeBare Then q = Asked(p, &H11CF3424922EADA0^, &HD8D64C00AA0070B6^)
        If q <> 0 Then
            If ComCall(q, 18) = 0 Then
                If ComCall(q, 15, VarPtr(k), 1) >= 0 Then ObjRelease p: p = q: q = 0: mBare = True: Bares = Bares + 1: Inside().GoBare True
            End If
            If q <> 0 Then ObjRelease q
        End If
        If Not mBare Then k = ComCall(p, 6)
        GoPlace = ComCall(p, 3, VarPtr(h))
        If GoPlace < 0 Or h = 0 Then Dress: ObjRelease p: GoPlace = &H80004005: Exit Function
        mPlace = p
        mAround = h
        info(0) = 40
        pos(2) = PixelsWide: pos(3) = PixelsHigh
        k = ComCall(p, 8, VarPtr(mFrame), VarPtr(mDoc), VarPtr(pos(0)), VarPtr(clip(0)), VarPtr(info(0)))
        ' (InvisibleAtRuntime: seen in a designer, UserMode = False)
        If (mMisc And &H400) = 0 Or Told(-709, True) = False Then
            If Not mBare Then Win32.SetParent Handle, h
            TakePlace VarPtr(pos(0))
            If Not WasShown Then TellControls Else mBox.Appear
            If Not mBare Then Reshape True
            If mBare Then Bare BareSpoil, 0, 0 Else Win32.ShowWindow Handle, 8     ' SW_SHOWNA
        End If
        If mClient <> 0 Then k = ComCall(mClient, 6)                      ' ShowObject
    End If
    If Acts Then
        Act
        If (mMisc And &H4400) = 0 And mPlace <> 0 Then If Not HasIt(FocusNow()) Then If ByTab Then mBox.Enter Win32.GetKeyState(16) < 0 Else GiveFocus Handle
    End If
End Function

Private Function HasIt(ByVal Window As LongLong) As Boolean
    If Window = 0 Then Exit Function
    HasIt = (Window = Handle)
    If Not HasIt Then HasIt = Win32.IsChild(Handle, Window) <> 0
End Function

' The container is to give it the keys first.
Private Sub Act()
    Dim p As LongLong, k As Long
    If mActing Or mPlace = 0 Then Exit Sub
    mActing = True
    k = ComCall(mPlace, 7)
    p = CarryActive(mAt)
    If mFrame <> 0 Then k = ComCall(mFrame, 8, p, 0): k = ComCall(mFrame, 7, 0)
    If mDoc <> 0 Then k = ComCall(mDoc, 8, p, 0): k = ComCall(mDoc, 7, 0)
    ObjRelease p
End Sub

Friend Sub ActNoMore()
    Dim k As Long
    If Not mActing Then Exit Sub
    mActing = False
    If mFrame <> 0 Then k = ComCall(mFrame, 8, 0, 0)
    If mDoc <> 0 Then k = ComCall(mDoc, 8, 0, 0)
    If mPlace <> 0 Then k = ComCall(mPlace, 10, 0)
End Sub

' Hide is raised, and the window goes back to where nobody sees it.
Friend Sub LeavePlace()
    Dim p As LongLong, k As Long, wasBare As Boolean
    If mPlace = 0 Then Exit Sub
    ActNoMore
    If mBare Then
        If mCaught <> 0 Then Bare BareHold, 0, 0
        If mHasIt Then k = ComCall(mPlace, 22, 0): LoseIt 0
        wasBare = True
    End If
    mBox.Disappear
    p = mPlace
    Dress
    mPlace = 0
    LookAgain
    If Handle <> 0 And Not wasBare Then
        Win32.ShowWindow Handle, 0
        Win32.SetParent Handle, MainWindow
    End If
    If wasBare Then k = ComCall(p, 16, 0) Else k = ComCall(p, 11)
    ObjRelease p
    LetGo mFrame: LetGo mDoc
End Sub

' ---------------------------------------------------------------- active without a window ("Controls without a window"): Windowless

Friend Property Get IsBare() As Boolean
    IsBare = mBare
End Property

Friend Property Get MayBeBare() As Boolean
    MayBeBare = mBare
    If mAt <> 0 And Not mBare Then MayBeBare = Inside().MayBeBare
End Property

' It is not so any more.
Private Sub Dress()
    If Not mBare Then Exit Sub
    mBare = False
    Bares = Bares - 1
    If mHasIt Then BareFocus = 0
    mHasIt = False: mWant = 0: mCaught = 0: mUnder = 0
    If mAt <> 0 Then Inside().GoBare False
    If Handle <> 0 Then Win32.KillTimer Handle, BARE_TIMER
End Sub

' The hidden window is kept at the place of the screen where the control is seen: places of the mouse and of menus are right then.
Private Sub Follow()
    Dim p(0 To 3) As Long, r(0 To 3) As Long
    p(0) = mAtX: p(1) = mAtY
    If Win32.ClientToScreen(mAround, VarPtr(p(0))) = 0 Then
        Win32.GetWindowRect mAround, VarPtr(p(0))                         ' (on Linux, where it is another module's: a control's window has no border)
        p(0) = p(0) + mAtX: p(1) = p(1) + mAtY
    End If
    Win32.GetWindowRect Handle, VarPtr(r(0))
    If r(0) = p(0) And r(1) = p(1) Then Exit Sub
    Win32.ScreenToClient MainWindow, VarPtr(p(0))
    Win32.SetWindowPos Handle, 0, p(0), p(1), 0, 0, 21                    ' SWP_NOSIZE, SWP_NOZORDER, SWP_NOACTIVATE
End Sub

' The rectangle R of the window H here (0: all of that) in the window of the container.
Private Sub Outward(ByVal H As LongLong, R() As Long)
    Dim a(0 To 3) As Long, b(0 To 3) As Long, k As Long
    If H = 0 Then H = Handle
    Win32.GetWindowRect Handle, VarPtr(a(0))
    Win32.GetWindowRect H, VarPtr(b(0))
    If R(2) = 0 And R(3) = 0 Then R(2) = b(2) - b(0): R(3) = b(3) - b(1)
    For k = 0 To 3
        R(k) = R(k) + b(k And 1) - a(k And 1) + IIf((k And 1) = 0, mAtX, mAtY)
    Next
End Sub

' FormData.BareAsks.
Friend Sub Bare(ByVal What As BareAsks, ByVal H As LongLong, ByVal P As LongLong)
    Dim r(0 To 3) As Long, k As Long, dc As LongLong, s As Shadow
    If Not mBare Or mPlace = 0 Then Exit Sub
    Select Case What
    Case BareWant
        If mHasIt Then GoTo_ H: Exit Sub
        mWant = H
        Act
        If mPlace = 0 Then Exit Sub
        If ComCall(mPlace, 22, 1) = 0 And Not mHasIt Then TakeIt 0        ' (a container whose window had it already sends no WM_SETFOCUS)
    Case BareSpoil
        If P <> 0 Then
            MemCopy VarPtr(r(0)), P, 16
            If r(2) <= r(0) Or r(3) <= r(1) Then Exit Sub
        End If
        Outward H, r
        k = ComCall(mPlace, 25, VarPtr(r(0)), 0)
    Case BareNow
        k = ComCall(mPlace, 29, 15, 0, 0, VarPtr(dc))
        If OleDcShared() Then Win32.UpdateWindow mAround
    Case BareHold
        mCaught = IIf(P = 0, 0, H)
        k = ComCall(mPlace, 20, P)
    Case BareTip
        If Not OleDcShared() Then Exit Sub                                ' (there the window here does: ToolTips.IsOver)
        r(0) = PlaceIn(MemLongLong(P + 8), 0): r(1) = PlaceIn(MemLongLong(P + 8), 16)
        r(2) = r(0) + 1: r(3) = r(1) + 1
        Outward H, r
        MemLongLong(P) = mAround
        MemLongLong(P + 8) = (CLngLng(r(0)) And 65535) Or (CLngLng(r(1)) And 65535) * 65536
    Case BareFetch, BarePut
        ObjAddRef P
        MemLongLong(VarPtr(s)) = P
        Outward H, r
        If Not OleDcShared() Then
            k = ComCall(mPlace, 30, s.Bits, VarPtr(r(0)), CLng(What = BarePut))
        ElseIf ComCall(mPlace, 23, 0, 1, VarPtr(dc)) >= 0 And dc <> 0 Then          ' OLEDC_NODRAW: as it is
            If What = BarePut Then s.Give dc, r(0), r(1) Else s.Fetch dc, r(0), r(1)
            k = ComCall(mPlace, 24, dc)
        End If
    End Select
End Sub

' ---------------------------------------------------------------- BackStyle 0 with a window: that has the shape of what is drawn

' Is it so (now)?
Private Sub LookAgain()
    Dim is1 As Boolean
    If mAt <> 0 And mPlace <> 0 And Not mBare Then is1 = Inside().SeesThrough
    If is1 = mShaped Then Exit Sub
    mShaped = is1
    Shapeds = Shapeds + IIf(is1, 1, -1)
    mWants = is1
    mDrawn = False
    Set mPicture = Nothing
    mRectCount = -1
    If is1 Then
        If mShapeCode = 0 Then mShapeCode = Win32.RegisterWindowMessageW(StrPtr("UbeShape"))
    ElseIf Handle <> 0 Then
        PutShape
    End If
End Sub

' The window H here is drawn into the picture: it is the control's own, or that of a UserControl with BackStyle 0 which stands on such a one.
Friend Function ShapeHas(ByVal H As LongLong) As Boolean
    If Not mShaped Or mAt = 0 Then Exit Function
    Do Until H = Inside().Handle
        If H = 0 Then Exit Function
        If Not IsGlass(H) Then Exit Function
        H = Win32.GetParent(H)
    Loop
    ShapeHas = (H <> 0)
End Function

Private Function IsGlass(ByVal H As LongLong) As Boolean
    Dim v As Visual
    Set v = VisualOf(H)
    If v Is Nothing Then Exit Function
    If TypeOf v Is UserControl Then IsGlass = v.SeesThrough
End Function

Friend Sub Reshape(ByVal Now1 As Boolean)
    Dim was As Boolean, k As Long, all() As String
    was = mShaped
    LookAgain
    If Not mShaped Then Exit Sub
    If Not Now1 Or mShaping Then
        If Not mWants Or Not was Then mWants = True: k = Win32.PostMessageW(Handle, 32774, 0, 0)
        Exit Sub
    End If
    If mWants Then
        mWants = False
        MakePicture
    ElseIf Not mDrawn Then
        Exit Sub
    End If
    mDrawn = False
    If mShaped And Not mPicture Is Nothing Then FindShape: ShowPicture Inside().Handle, 0, 0
#If Linux Then
    ' (nothing is painted where the shape was not yet)
    If mKids = mKidsWere Then Exit Sub
    mKidsWere = mKids
    all = Split(mKids, " ")
    For k = 0 To UBound(all) - 1 Step 3
        Win32.RedrawWindow CLngLng(all(k)), 0, 0, 1157                      ' RDW_INVALIDATE, RDW_ERASE, RDW_ALLCHILDREN, RDW_FRAME
    Next
#End If
End Sub

Friend Function ShapeDc(ByVal Dc As LongLong) As LongLong
    Dim k As Long
    If Not mShaped Or mPicture Is Nothing Then Exit Function
    If Dc <> 0 Then
        If Dc = mPicture.Dc Then ShapeDc = Dc
        Exit Function
    End If
    ShapeDc = mPicture.Dc
    If Not mDrawn And Not mShaping Then mDrawn = True: k = Win32.PostMessageW(Handle, 32774, 0, 0)
End Function

' Paints all of it on the color of its container, but for one bit: so what is painted is known, and the edges of letters look right.
Private Sub MakePicture()
    Dim r(0 To 3) As Long, brush As LongLong, h As LongLong
    h = Inside().Handle
    Win32.GetClientRect h, VarPtr(r(0))
    If r(2) <= 0 Or r(3) <= 0 Then Set mPicture = Nothing: Exit Sub
    mShaping = True
#If Linux Then
    mKids = ""
#End If
    Set mPicture = New Shadow
    mPicture.Start r(2), r(3)
    brush = Win32.CreateSolidBrush(RealColor(Told(-701, vbButtonFace)) Xor 65536)
    Win32.FillRect mPicture.Dc, VarPtr(r(0)), brush
    Win32.DeleteObject brush
    mKey = MemLong(mPicture.Bits) And &HFFFFFF
    Inside().PaintNow mPicture.Dc
    If mAt <> 0 And Handle <> 0 Then AddWindows h, 0, 0
    mShaping = False
End Sub

' What has a window of its own on the window H, which is at X, Y of the picture: all of it belongs to the shape.
Private Sub AddWindows(ByVal H As LongLong, ByVal X As Long, ByVal Y As Long)
    Dim k As LongLong, a(0 To 3) As Long, p(0 To 1) As Long, w As Long, i As Long, brush As LongLong
    k = Win32.GetWindow(H, 5)
    If k <> 0 Then k = Win32.GetWindow(k, 1)
    Do While k <> 0
        If (Win32.GetWindowLongPtrW(k, -16) And &H10000000) <> 0 Then
            Win32.GetWindowRect k, VarPtr(a(0))
            p(0) = a(0): p(1) = a(1)
            Win32.ScreenToClient H, VarPtr(p(0))
            If IsGlass(k) Then
                w = a(2) - a(0)
                If w > 0 And a(3) > a(1) Then PaintTree k, mPicture.Dc, X + p(0), Y + p(1), 0, 0
                AddWindows k, X + p(0), Y + p(1)
            Else
                a(2) = a(2) - a(0) + p(0) + X: a(3) = a(3) - a(1) + p(1) + Y
                a(0) = p(0) + X: a(1) = p(1) + Y
#If Linux Then
                mKids = mKids & k & " " & a(0) & "," & a(1) & " " & a(2) & "," & a(3) & " "
#End If
                brush = Win32.CreateSolidBrush(RealColor(Told(-701, vbButtonFace)))
                Win32.FillRect mPicture.Dc, VarPtr(a(0)), brush
                Win32.DeleteObject brush
            End If
        End If
        k = Win32.GetWindow(k, 3)
    Loop
End Sub

' The rectangles of what is not mKey in the picture; the window gets that shape when it is another one.
Private Sub FindShape()
    Dim r() As Long, n As Long, x As Long, y As Long, w As Long, h As Long, from As Long, p As LongLong, i As Long, k As Long, last As Long, first As Long
    Dim o(0 To 3) As Long, c(0 To 1) As Long, a(0 To 3) As Long, same As Boolean
    w = mPicture.Wide: h = mPicture.High
    p = mPicture.Bits
    ReDim r(0 To 255)
    ' (a border around it)
    Win32.GetWindowRect Inside().Handle, VarPtr(o(0))
    Win32.ClientToScreen Inside().Handle, VarPtr(c(0))
    c(0) = c(0) - o(0): c(1) = c(1) - o(1)
    o(2) = o(2) - o(0): o(3) = o(3) - o(1)
    If c(0) > 0 Or c(1) > 0 Then
        For i = 0 To 3
            a(0) = IIf(i = 3, c(0) + w, 0): a(1) = IIf(i = 1, c(1) + h, 0)
            a(2) = IIf(i = 2, c(0), o(2)): a(3) = IIf(i = 0, c(1), o(3))
            For k = 0 To 3: r(n * 4 + k) = a(k): Next
            n = n + 1
        Next
    End If
    last = n
    For y = 0 To h - 1
        first = n
        x = 0
        Do While x < w
            If (MemLong(p + x * 4^) And &HFFFFFF) = mKey Then
                x = x + 1
            Else
                from = x
                Do While x < w
                    If (MemLong(p + x * 4^) And &HFFFFFF) = mKey Then Exit Do
                    x = x + 1
                Loop
                If n * 4 + 3 > UBound(r) Then ReDim Preserve r(0 To n * 8 + 7)
                r(n * 4) = from + c(0): r(n * 4 + 1) = y + c(1): r(n * 4 + 2) = x + c(0): r(n * 4 + 3) = y + 1 + c(1)
                n = n + 1
            End If
        Loop
        p = p + w * 4^
        ' (the same as in the row above: those become higher)
        same = (n - first = first - last And n > first)
        For i = 0 To n - first - 1
            If Not same Then Exit For
            same = (r((first + i) * 4) = r((last + i) * 4) And r((first + i) * 4 + 2) = r((last + i) * 4 + 2) And r((last + i) * 4 + 3) = y + c(1))
        Next
        If same Then
            For i = last To first - 1: r(i * 4 + 3) = y + 1 + c(1): Next
            n = first
        Else
            last = first
        End If
    Next
    same = (n = mRectCount)
    For i = 0 To n * 4 - 1
        If Not same Then Exit For
        same = (r(i) = mRects(i))
    Next
    If same Then Exit Sub
    mRects = r
    mRectCount = n
    PutShape
End Sub

Private Sub PutShape()
    Dim at As LongLong
    If mRectCount > 0 Then at = VarPtr(mRects(0))
    If mAround <> 0 And mShapeCode <> 0 Then Win32.SendMessageW mAround, mShapeCode, mRectCount, at
    ShapeWindow Handle, mRectCount, at, mRegion
End Sub

' The picture, of which the window H has what is at X, Y.
Private Sub ShowPicture(ByVal H As LongLong, ByVal X As Long, ByVal Y As Long)
    Dim dc As LongLong, r(0 To 3) As Long, k As LongLong, p(0 To 1) As Long
    Win32.GetClientRect H, VarPtr(r(0))
    dc = Win32.GetDC(H)
    Win32.BitBlt dc, 0, 0, r(2), r(3), mPicture.Dc, X, Y, &HCC0020
    Win32.ReleaseDC H, dc
    k = Win32.GetWindow(H, 5)
    Do While k <> 0
        If (Win32.GetWindowLongPtrW(k, -16) And &H10000000) <> 0 Then
            If IsGlass(k) Then
                p(0) = 0: p(1) = 0
                Win32.ClientToScreen k, VarPtr(p(0))
                Win32.ScreenToClient H, VarPtr(p(0))
                ShowPicture k, X + p(0), Y + p(1)
            End If
        End If
        k = Win32.GetWindow(k, 2)
    Loop
End Sub

' The focus of the container is the control's now. Other: the window that had it.
Private Sub TakeIt(ByVal Other As LongLong)
    Dim h As LongLong
    mHasIt = True
    h = mWant
    mWant = 0
    If h = 0 Then h = Handle
    BareFocus = h
    Win32.SendMessageW h, 7, Other, 0
End Sub

Private Sub LoseIt(ByVal Other As LongLong)
    Dim h As LongLong
    h = BareFocus
    mHasIt = False
    BareFocus = 0
    If h <> 0 Then Win32.SendMessageW h, 8, Other, 0
End Sub

' It goes from one window here to another.
Private Sub GoTo_(ByVal H As LongLong)
    Dim old As LongLong
    old = BareFocus
    If old = H Then Exit Sub
    BareFocus = H
    If old <> 0 Then Win32.SendMessageW old, 8, H, 0
    If BareFocus = H Then Win32.SendMessageW H, 7, old, 0
End Sub

' The window here that gets the mouse at the place L of the screen, 0: none does, what is behind the control gets it (Asks: the control itself
' is asked too, which its container has done already before it sends a message).
Private Function WindowAt(ByVal L As LongLong, Optional ByVal Asks As Boolean) As LongLong
    Dim h As LongLong, k As LongLong, r(0 To 3) As Long, x As Long, y As Long
    x = PlaceIn(L, 0): y = PlaceIn(L, 16)
    k = Inside().Handle
    Win32.GetWindowRect k, VarPtr(r(0))
    If x < r(0) Or x >= r(2) Or y < r(1) Or y >= r(3) Then Exit Function
    ' (what is on a window is asked before that itself is)
    Do
        h = k
        k = Win32.GetWindow(h, 5)                                         ' GW_CHILD: the first is in front
        Do While k <> 0
            If (Win32.GetWindowLongPtrW(k, -16) And &H10000000) <> 0 Then
                Win32.GetWindowRect k, VarPtr(r(0))
                If x >= r(0) And x < r(2) And y >= r(1) And y < r(3) Then If Win32.SendMessageW(k, 132, 0, L) <> -1 Then Exit Do
            End If
            k = Win32.GetWindow(k, 2)
        Loop
    Loop While k <> 0
    If Asks And h = Inside().Handle Then If Win32.SendMessageW(h, 132, 0, L) = -1 Then h = 0
    WindowAt = h
End Function

Private Function OnScreen(ByVal X As Long, ByVal Y As Long) As LongLong
    Dim r(0 To 3) As Long
    Win32.GetWindowRect Handle, VarPtr(r(0))
    OnScreen = (CLngLng(X - mAtX + r(0)) And 65535) Or (CLngLng(Y - mAtY + r(1)) And 65535) * 65536
End Function

' For IViewObjectEx: whether the control is what is seen, or takes the mouse, at a place in it. HitResultConstants.
Friend Function HitOf(ByVal X As Long, ByVal Y As Long) As Long
    Dim c As UserControl
    Set c = Inside()
    If X < 0 Or Y < 0 Or X >= PixelsWide Or Y >= PixelsHigh Then Exit Function
    HitOf = c.HitAt(X, Y)
    If HitOf < 0 Then HitOf = 0
    ' (what has a window of its own on it takes the mouse there)
    If HitOf < 3 And mBare And Handle <> 0 Then
        Follow
        Select Case WindowAt(OnScreen(X + mAtX, Y + mAtY))
        Case 0, c.Handle
        Case Else: HitOf = 3
        End Select
    End If
End Function

Friend Property Get IsSolid() As Boolean
    IsSolid = Not Inside().SeesThrough
End Property

' The mouse is not on H any more, but on Now1.
Private Sub Passes(ByVal Now1 As LongLong)
    Dim h As LongLong
    If Now1 = mUnder Then Exit Sub
    h = mUnder
    mUnder = Now1
    If h <> 0 Then Win32.SendMessageW h, 675, 0, 0                        ' WM_MOUSELEAVE
    If Not OleDcShared() Then Exit Sub                                    ' (UBE's own container on Linux says when it leaves)
    If Now1 = 0 Then
        If Handle <> 0 Then Win32.KillTimer Handle, BARE_TIMER
    ElseIf h = 0 Then
        Win32.SetTimer Handle, BARE_TIMER, 100, 0
    End If
End Sub

Private Sub LookForMouse()
    Dim p As LongLong
    If mCaught <> 0 Then Exit Sub
    Win32.GetCursorPos VarPtr(p)
    If Win32.WindowFromPoint(p) = mAround Then
        Follow
        If WindowAt((p And 65535) Or ((p \ 65536) \ 65536 And 65535) * 65536, True) <> 0 Then Exit Sub
    End If
    Passes 0
End Sub

' IOleInPlaceObjectWindowless.OnWindowMessage: a message that the container's window got and that is for the control. 1: it has no use for it.
Friend Function BareMessage(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong, ByRef Result As LongLong) As Long
    Dim h As LongLong, at As LongLong, p As LongLong, q(0 To 1) As Long
    BareMessage = 1
    If Not mBare Or Handle = 0 Then Exit Function
    Select Case Msg
    Case 512 To 521, 523 To 525, 673
        Follow
        If Win32.IsWindowEnabled(Inside().Handle) = 0 Then Exit Function
        at = OnScreen(PlaceIn(L, 0), PlaceIn(L, 16))
        h = mCaught
        If h = 0 Then h = WindowAt(at)

        If mCaught = 0 Then Passes h
        If h = 0 Or Not mBare Then Exit Function
        q(0) = PlaceIn(at, 0): q(1) = PlaceIn(at, 16)
        Win32.ScreenToClient h, VarPtr(q(0))
        Result = Win32.SendMessageW(h, Msg, W, (CLngLng(q(0)) And 65535) Or (CLngLng(q(1)) And 65535) * 65536)
        BareMessage = 0
    Case 32                                        ' WM_SETCURSOR
        Win32.GetCursorPos VarPtr(p)
        Follow
        h = mCaught
        If h = 0 Then h = WindowAt((p And 65535) Or ((p \ 65536) \ 65536 And 65535) * 65536)
        If h = 0 Then Exit Function
        Result = Win32.SendMessageW(h, Msg, h, L)
        If Result <> 0 Then BareMessage = 0
    Case 7: If Not mHasIt Then TakeIt W
        BareMessage = 0
    Case 8: If mHasIt Then LoseIt W
        BareMessage = 0
    Case 256 To 265, 269 To 271, 135, 31, 83
        h = BareFocus
        If h = 0 Or Not mHasIt Then h = Inside().Handle
        Result = Win32.SendMessageW(h, Msg, W, L)
        If Msg < 260 Or Msg > 263 Then BareMessage = 0                    ' (Alt with a letter may be the container's menu)
    Case 533                                       ' WM_CAPTURECHANGED
        h = mCaught
        mCaught = 0
        If h <> 0 Then Win32.SendMessageW h, Msg, 0, 0
        BareMessage = 0
    Case 675
        Passes 0
        BareMessage = 0
    End Select
End Function

' The window H and what is on it, as it looks, at X, Y of Dc, of the size W, High there (0: its own).
Private Sub PaintTree(ByVal H As LongLong, ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal High As Long)
    Dim r(0 To 3) As Long, a(0 To 3) As Long, s As Shadow, c As UserControl, k As LongLong
    Win32.GetClientRect H, VarPtr(r(0))
    If r(2) <= 0 Or r(3) <= 0 Then Exit Sub
    If Not TypeOf VisualOf(H) Is UserControl Then Exit Sub
    Set c = VisualOf(H)
    Set s = New Shadow
    s.Start r(2), r(3)
    s.Fetch Dc, X, Y, W, High
    c.PaintNow s.Dc
    k = Win32.GetWindow(H, 5)
    If k <> 0 Then k = Win32.GetWindow(k, 1)                              ' GW_HWNDLAST: the one behind the others
    Win32.GetWindowRect H, VarPtr(r(0))
    Do While k <> 0
        If (Win32.GetWindowLongPtrW(k, -16) And &H10000000) <> 0 Then
            Win32.GetWindowRect k, VarPtr(a(0))
            PaintTree k, s.Dc, a(0) - r(0), a(1) - r(1), 0, 0
        End If
        k = Win32.GetWindow(k, 3)                                         ' GW_HWNDPREV
    Loop
    s.Give Dc, X, Y, W, High
End Sub

' For a container on Linux: the same with its pixels, 4 bytes each.
Friend Sub DrawPixels(ByVal Bits As LongLong, ByVal W As Long, ByVal H As Long)
    Dim s As Shadow
    Settle Nothing
    Set s = New Shadow
    s.Start W, H
    s.Take Bits
    DrawAt s.Dc, 0, 0, W, H
    MemCopy Bits, s.Bits, CLngLng(s.Wide) * s.High * 4
End Sub

' ---------------------------------------------------------------- focus and keys

' A window in it gets the focus, or loses it to Other.
Friend Sub FocusSeen(ByVal Comes As Boolean, ByVal Other As LongLong)
    Dim k As Long
    If HasIt(Other) Or (mPlace = 0 And Not mLent) Then Exit Sub
    If Comes Then Act
    If mControlSite <> 0 Then k = ComCall(mControlSite, 8, -CLng(Comes))
    If Not Comes And Other <> 0 Then If VisualOf(Other) Is Nothing Then FocusCame -1
End Sub

' Tab came to it from the container: its first control, or with Shift its last.
Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim ps(0 To 8) As LongLong
    If mBare And Msg = 275 Then If W = BARE_TIMER Then LookForMouse: OnMessage = True: Exit Function
    If mShaped Then
        Select Case Msg
        Case 32774: Reshape True: OnMessage = True: Exit Function          ' WM_APP + 6
        Case 132: Result = -1: OnMessage = True: Exit Function              ' WM_NCHITTEST: what the control does not want is for the container
        Case 20: Result = 1: OnMessage = True: Exit Function                ' WM_ERASEBKGND
        Case 15                                                             ' WM_PAINT
            Win32.BeginPaint Handle, VarPtr(ps(0)): Win32.EndPaint Handle, VarPtr(ps(0))
            OnMessage = True
            Exit Function
        End Select
    End If
    If Msg = 7 Then
        If Win32.GetKeyState(9) < 0 And mBox.CanFocus() Then mBox.Enter Win32.GetKeyState(16) < 0: OnMessage = True: Exit Function
    ElseIf Msg = 130 Then                          ' WM_NCDESTROY: the container's window is gone, and this one with it
        If Handle <> 0 Then Handle = 0: Carried = Carried - 1
    End If
    OnMessage = FormMessage(Msg, W, L, Result)
End Function

' A key that the container asks about before the window gets it. 0: it is used up, 1: it is not.
' The table of its letters, which a container has until it asks again.
Friend Sub KeepKeys(ByVal Table As LongLong)
    Dim k As Long
    If mKeys <> 0 Then k = Win32.DestroyAcceleratorTable(mKeys)
    mKeys = Table
End Sub

Friend Function TakesKey(ByVal Msg As LongLong) As Long
    Dim h As LongLong, key As LongLong, what As Long, v As Visual, code As LongLong, m(0 To 5) As LongLong
    TakesKey = 1
    h = MemLongLong(Msg): what = MemLong(Msg + 8): key = MemLongLong(Msg + 16)
    If mBare Then
        If Not mHasIt Then Exit Function
        MemCopy VarPtr(m(0)), Msg, 48
        h = BareFocus
        m(0) = h
        If KeyGiven(VarPtr(m(0))) Then TakesKey = 0: Exit Function
    Else
        If Not HasIt(h) Then Exit Function
        If KeyGiven(Msg) Then TakesKey = 0: Exit Function
    End If
    If what <> 256 Then Exit Function
    Set v = VisualOf(h)
    If Win32.GetKeyState(17) >= 0 Or key = 13 Then
        ' (the arrows and their like, Enter and Tab: to a control that wants them itself, not to the container)
        code = Win32.SendMessageW(h, 135, key, Msg)                       ' WM_GETDLGCODE
        Select Case key
        Case 33 To 40, 45, 46
            If (code And 5) <> 0 Then TakesKey = 0
            If Not v Is Nothing Then If v Is v.FormOf() Then TakesKey = 0
        Case 9: If (code And 6) <> 0 Then TakesKey = 0
        Case 13: If (code And 4) <> 0 Then TakesKey = 0
        End Select
        If Not v Is Nothing Then If v.KeepsKey(key) Then TakesKey = 0
        If TakesKey = 0 Then
            If mBare Then
                Win32.SendMessageW h, 256, key, MemLongLong(Msg + 24)
                If key = 9 Or key = 13 Then Win32.SendMessageW h, 258, key, MemLongLong(Msg + 24)
            Else
                Win32.TranslateMessage Msg
                Win32.DispatchMessageW Msg
            End If
            FocusMoves
            Exit Function
        End If
    End If
    If mControlSite = 0 Then Exit Function
    If key <> 9 And key <> 13 And key <> 27 And (key < 37 Or key > 40) Then Exit Function
    If ComCall(mControlSite, 7, Msg, ShiftNow()) = 0 Then TakesKey = 0
End Function

' The letters that it wants with Alt: a text with each once.
Friend Function Letters() As String
    Dim list() As LongLong, n As Long, i As Long, k As Long, c As Control
    ReDim list(0 To 63)
    Gather list, n
    For i = 0 To n - 1
        Set c = ControlAt(list(i))
        For k = 48 To 90
            If c.HasLetter(k) Then If InStr(Letters, Chr$(k)) = 0 Then Letters = Letters & Chr$(k)
        Next
    Next
End Function

' The container says that such a key was pressed while something else has the focus.
Friend Function PressLetter(ByVal Msg As LongLong) As Boolean
    Dim k As Long, key As LongLong
    key = MemLongLong(Msg + 16)
    If MemLong(Msg + 8) = 256 And (key = 13 Or key = 27) Then
        If key = 13 Then mBox.Press Else mBox.PressCancel
        Exit Function
    End If
    If MemLong(Msg + 8) = 256 Or MemLong(Msg + 8) = 260 Then k = Win32.MapVirtualKeyW(key, 2) Else k = AscW(UCase$(ChrW$(key And 65535)))
    PressLetter = AccessKey(k)
End Function

' ---------------------------------------------------------------- a picture of it

Friend Sub DrawAt(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
    Dim p As StdPicture
    Settle Nothing
    If MayBeBare Then If Win32.GetDeviceCaps(Dc, 2) = 1 Then PaintTree Inside().Handle, Dc, X, Y, W, H: Exit Sub       ' DT_RASDISPLAY
    Set p = Looks()
    p.Draw Dc, X, Y, W, H, 0, 0, p.PixW, p.PixH, &HCC0020
End Sub
