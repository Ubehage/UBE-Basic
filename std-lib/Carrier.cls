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

' The number that the library gives the member Name, -1: it has none.
Private Function IdOf(ByVal Name As String) As Long
    Dim p As LongLong, g As Guid, at As LongLong, k As Long
    IdOf = -1
    If Name = "" Then Exit Function
    g.Lo = &H20400^: g.Hi = TAIL
    If ComQuery(mAt, VarPtr(g), VarPtr(p)) < 0 Then Exit Function
    g.Lo = 0: g.Hi = 0
    at = StrPtr(Name)
    If ComCall(p, 5, VarPtr(g), VarPtr(at), 1, SysTextLcid(), VarPtr(k)) >= 0 Then IdOf = k
    ObjRelease p
End Function

Friend Sub HasChanged(ByVal Name As String)
    Dim i As Long, id As Long, k As Long
    If mSettled Then mDirty = True
    For i = 8 To 15
        If mSinks(i) <> 0 Then
            If id = 0 Then id = IdOf(Name)
            k = ComCall(mSinks(i), 3, id)
        End If
    Next
    ViewIs
End Sub

Friend Function MayChange(ByVal Name As String) As Boolean
    Dim i As Long
    MayChange = True
    For i = 8 To 15
        If mSinks(i) <> 0 Then If ComCall(mSinks(i), 4, IdOf(Name)) = 1 Then MayChange = False: Exit Function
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
    Win32.GetWindowRect Handle, VarPtr(r(0))
    Win32.ScreenToClient Win32.GetParent(Handle), VarPtr(r(0))
    r(2) = r(0) + ToPixels(Wide): r(3) = r(1) + ToPixels(High)
    k = ComCall(mPlace, 14, VarPtr(r(0)))
End Sub

' At: a RECT in the window of the container.
Friend Sub TakePlace(ByVal At As LongLong)
    Dim x As Long, y As Long
    If At = 0 Then Exit Sub
    x = MemLong(At): y = MemLong(At + 4)
    TakeSize MemLong(At + 8) - x, MemLong(At + 12) - y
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
    If HasIt(Win32.GetFocus()) Or Not mBox.CanFocus() Then Exit Function
    mBox.Enter Win32.GetKeyState(16) < 0
    TabIn = HasIt(Win32.GetFocus())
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
    Dim p As LongLong, h As LongLong, pos(0 To 3) As Long, clip(0 To 3) As Long, info(0 To 3) As LongLong, k As Long
    If mPlace = 0 Then
        Settle Nothing
        p = Asked(mClient, &H119^, TAIL)
        If p = 0 Then GoPlace = &H80004005: Exit Function
        If ComCall(p, 5) <> 0 Then ObjRelease p: GoPlace = &H80004005: Exit Function
        k = ComCall(p, 6)
        GoPlace = ComCall(p, 3, VarPtr(h))
        If GoPlace < 0 Or h = 0 Then ObjRelease p: GoPlace = &H80004005: Exit Function
        mPlace = p
        info(0) = 40
        pos(2) = PixelsWide: pos(3) = PixelsHigh
        k = ComCall(p, 8, VarPtr(mFrame), VarPtr(mDoc), VarPtr(pos(0)), VarPtr(clip(0)), VarPtr(info(0)))
        ' (InvisibleAtRuntime: seen in a designer, UserMode = False)
        If (mMisc And &H400) = 0 Or Told(-709, True) = False Then
            Win32.SetParent Handle, h
            TakePlace VarPtr(pos(0))
            If Not WasShown Then TellControls Else mBox.Appear
            Win32.ShowWindow Handle, 8                                    ' SW_SHOWNA
        End If
        If mClient <> 0 Then k = ComCall(mClient, 6)                      ' ShowObject
    End If
    If Acts Then
        Act
        If (mMisc And &H4400) = 0 And mPlace <> 0 Then If Not HasIt(Win32.GetFocus()) Then If ByTab Then mBox.Enter Win32.GetKeyState(16) < 0 Else Win32.SetFocus Handle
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
    Dim p As LongLong, k As Long
    If mPlace = 0 Then Exit Sub
    ActNoMore
    mBox.Disappear
    p = mPlace
    mPlace = 0
    If Handle <> 0 Then
        Win32.ShowWindow Handle, 0
        Win32.SetParent Handle, MainWindow
    End If
    k = ComCall(p, 11)
    ObjRelease p
    LetGo mFrame: LetGo mDoc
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
    Dim h As LongLong, key As LongLong, what As Long, v As Visual, code As LongLong
    TakesKey = 1
    h = MemLongLong(Msg): what = MemLong(Msg + 8): key = MemLongLong(Msg + 16)
    If Not HasIt(h) Then Exit Function
    If KeyGiven(Msg) Then TakesKey = 0: Exit Function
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
            Win32.TranslateMessage Msg
            Win32.DispatchMessageW Msg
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
    Set p = Looks()
    p.Draw Dc, X, Y, W, H, 0, 0, p.PixW, p.PixH, &HCC0020
End Sub
