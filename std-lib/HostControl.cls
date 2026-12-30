VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "HostControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What a form sees of an ActiveX control (compiler/DESIGN.md "Hosting ActiveX controls"): a window of its own on the form, with the control's
' window in it. For each class of controls that the compiler knows it makes a class that extends this one with the control's own members and
' events (ComTypes.WriteHost). One that is known only when the program runs is this class itself: Late.bas finds its members in the control.
' The interfaces that the control calls are in Hosts.bas.
Option Explicit
Inherits VBControlExtender

Private Const TAIL As LongLong = &H46000000000000C0^
Private Const CP_TAIL As LongLong = &H071D3400AA009CB6^

Private mClass As String          ' its ProgID, when only the running program knows it
Private mAdded As Boolean         ' Controls.Add made it: it starts afresh
Private mMade As Boolean          ' its form has made it, until its window goes
Private mObj As LongLong          ' the control: its IUnknown,
Private mDisp As LongLong         ' IDispatch,
Private mOle As LongLong          ' IOleObject,
Private mCtl As LongLong          ' IOleControl,
Private mPlace As LongLong        ' while it is active in place: IOleInPlaceObject,
Private mAct As LongLong          ' IOleInPlaceActiveObject,
Private mFace As LongLong         ' and the interface that its members are called on, with
Private mFaceLo As LongLong       ' the IID of that
Private mFaceHi As LongLong
Private mSite As LongLong         ' what the control calls (Hosts.SiteNew)
Private mTeller As LongLong       ' what gets its events for ObjectEvent (Hosts.TellerNew)
Private mMisc As Long             ' OLEMISC_
Private mOurs As Boolean          ' UBE made it: it is active only while it is seen, so that its Show and Hide come when they should
Private mWide As Long             ' the size that it was told, in pixels
Private mHigh As Long
Private mNote As LongLong         ' what the control tells of its properties that show fields (HostBinds.NoteNew)
Private mBindList As String       ' these, and their numbers
Private mBindIds As String
Private mGoing As Boolean         ' it is getting the focus
Private mBare As LongLong         ' while it has no window in this one ("Controls without a window"): IOleInPlaceObjectWindowless,
Private mView As LongLong         ' and IViewObjectEx, or IViewObject
Private mSeesAll As Boolean       ' it is that Ex
Private mGlass As Boolean         ' what is behind it shows
Private mMouseIn As Boolean
Private mRegion As LongLong       ' it has BackStyle 0 and a window: the shape that this one has too, in what it stands on (0: all of it)

' ---------------------------------------------------------------- what the compiler writes in the classes that extend this one

' "CLSID|file|Library.Class|license key"; the first two are empty when the compiler did not find the control.
Friend Function [@about]() As String
    [@about] = "||" & mClass
End Function

' Its bindable properties (ComTypes.BindablesOf).
Friend Function [@binds]() As String
End Function

' Its events: to the handlers, or (Nothing) not any more.
Friend Sub [@join](ByVal [@o] As Object)
End Sub

' The control's interface with that IID, borrowed.
Friend Function [@face](ByVal Lo As LongLong, ByVal Hi As LongLong) As LongLong
    If mObj = 0 Then Ready
    If mObj = 0 Then RaiseNumber 91
    If mFace = 0 Or mFaceLo <> Lo Or mFaceHi <> Hi Then
        LetGo mFace
        mFace = Asked(Lo, Hi)
        If mFace = 0 Then RaiseNumber 430
        mFaceLo = Lo: mFaceHi = Hi
    End If
    [@face] = mFace
End Function

' ---------------------------------------------------------------- data binding

Friend Function BindNames() As String
    Dim n As Variant
    If mObj = 0 Then Exit Function
    mBindList = [@binds]
    If mClass <> "" Then mBindList = BindableOf(mDisp)
    For Each n In Split(mBindList, "|")
        If n <> "" Then mBindIds = mBindIds & NumberOf(mDisp, n) & "|"
    Next
    BindNames = mBindList
    If mNote = 0 And mBindList <> "" Then mNote = NoteNew(ObjPtr(Me), mObj, AddressOf HostBinds.HostHears): NoteProc = AddressOf HostBinds.NoteEnd
End Function

' The control says that its property with that number has another value (-1: any may have).
Friend Sub IdChanged(ByVal Id As Long)
    Dim names() As String, ids() As String, i As Long
    names = Split(mBindList, "|"): ids = Split(mBindIds, "|")
    For i = 0 To UBound(names) - 1
        If Id = -1 Or Val(ids(i)) = Id Then PropertyAltered names(i)
    Next
End Sub

' ---------------------------------------------------------------- its life

' (TypeName)
Friend Function ClassText() As String
    Dim p() As String
    ClassText = "HostControl"
    If mDisp <> 0 Then ClassText = SysComTypeName(mDisp)
    p = Split(mClass, ".")
    If UBound(p) > 0 And (ClassText = "Unknown" Or ClassText = "Object") Then ClassText = p(1)
End Function

' The program has the control's license key in it.
Friend Function HasKey() As Boolean
    HasKey = (AboutIt()(3) <> "")
End Function

Private Function AboutIt() As String()
    Dim s As String
    s = [@about]()
    If UBound(Split(s, "|")) < 3 Then s = s & "|"
    AboutIt = Split(s, "|", 4)
End Function

Friend Sub Known(ByVal Class As String)
    mClass = Class
End Sub

Friend Sub Reset()
    ResetExtender
    mAdded = False
End Sub

Friend Sub StartSize()
    StartAs 0, 0
    mAdded = True
End Sub

Friend Function KeepObject(ByVal Name As String, ByVal Clsid As String) As PropertyBag
    Set KeepObject = Kept.KeepObject(Name, Clsid)
End Function

Private Sub LetGo(ByRef P As LongLong)
    Dim q As LongLong
    q = P
    P = 0
    If q <> 0 Then ObjRelease q
End Sub

' The control as the interface Lo, Hi, counted; 0: it does not have that.
Private Function Asked(ByVal Lo As LongLong, ByVal Hi As LongLong) As LongLong
    Dim g As Guid
    g.Lo = Lo: g.Hi = Hi
    Asked = SysComQuery(mObj, VarPtr(g))
End Function

Friend Sub Build()
    Dim about() As String, id As Guid, hr As Long, seen As Boolean, r(0 To 3) As Long, size(0 To 1) As Long, box As LongLong
    HostsReady
    If mClass <> "" Then HostTypeName = AddressOf Hosts.TypeNameOf
    about = AboutIt()
    If about(0) <> "" Then GuidOf about(0), VarPtr(id)
    If about(3) = "" Then about(3) = Licenses.KeyOf(about(2))
    mObj = SysComRaw(about(2), IIf(about(0) = "", 0, VarPtr(id)), about(1), hr, about(3))
    If mObj = 0 And hr = &H80040112 Then                                    ' CLASS_E_NOTLICENSED
        Err.Raise 747, , "No design-time license information found for control '" & about(2) & "'.  Contact the vendor for control '" & about(2) & _
            "' to obtain a design-time license."
    End If
    If mObj <> 0 Then mOle = Asked(&H112^, TAIL)
    If mOle = 0 Then
        LetGo mObj
        If about(1) = "" Then about(1) = about(2)
        Err.Raise 339, , "Component '" & about(1) & "' or one of its dependencies not correctly registered: a file is missing or invalid"
    End If
    mMade = True
    mDisp = Asked(&H20400^, TAIL)
    mCtl = Asked(&H101ABAB4B196B288^, CP_TAIL)
    mOurs = SysComIsOurs(mObj)
    If ComCall(mOle, 22, 1, VarPtr(mMisc)) < 0 Then mMisc = 0
    mSite = SiteNew(ObjPtr(Me))
    If (mMisc And &H20000) <> 0 Then hr = ComCall(mOle, 3, mSite)           ' OLEMISC_SETCLIENTSITEFIRST
    LoadBag
    If (mMisc And &H20000) = 0 Then hr = ComCall(mOle, 3, mSite)
    If TwipsWidth = 0 And TwipsHeight = 0 Then
        If ComCall(mOle, 18, 1, VarPtr(size(0))) >= 0 Then PutSize TwipsLeft, TwipsTop, ToTwips(FromMetric(size(0))), ToTwips(FromMetric(size(1)))
    End If
    seen = OwnShown
    OwnShown = False
    MakeWindow PLAIN_CLASS, &H2000000, 0, "", True                          ' WS_CLIPCHILDREN
    OwnShown = seen
    mWide = -1
    TellSize
    Join1
    If IsHidden Then FormObject(FormAddress).LessTabs: Exit Sub
    If seen Then Win32.ShowWindow Handle, 8
    If Not mOurs Then Activate
    If FormObject(FormAddress).WasShown Then Appear
End Sub

' InvisibleAtRuntime: it has no place on the form.
Private Property Get IsHidden() As Boolean
    If (mMisc And &H400) <> 0 Then IsHidden = FormObject(FormAddress).Told(-709, True)     ' (in the IDE's designer it is seen)
End Property

' It gets its properties.
Private Sub LoadBag()
    Dim p As LongLong, b As Variant, hr As Long, s As LongLong
    hr = -1
    If Not mAdded Then
        If Kept.Raw("OleObjectBlob", b) Then
            LoadBytes b
            Exit Sub
        End If
        p = Asked(&H11CE42CB37D84F60^, &H51B84B00AA003581^)                 ' IPersistPropertyBag
        If p <> 0 Then
            s = BagNew(Kept)
            hr = ComCall(p, 5, s, 0)
            ObjRelease s
            ObjRelease p
        End If
        If hr >= 0 Then Exit Sub
    End If
    StartFresh
End Sub

Private Sub StartFresh()
    Dim p As LongLong, hr As Long, s As LongLong
    p = Asked(&H101B4E077FD52380^, &H13C72E2B00082DAE^)                     ' IPersistStreamInit
    If p <> 0 Then hr = ComCall(p, 8): ObjRelease p: Exit Sub
    p = Asked(&H11CE42CB37D84F60^, &H51B84B00AA003581^)
    If p <> 0 Then hr = ComCall(p, 4): ObjRelease p: Exit Sub
    p = Asked(&H10A^, TAIL)                                                 ' IPersistStorage
    If p = 0 Then Exit Sub
    s = OleStorage(0, 0)
    If s <> 0 Then hr = ComCall(p, 5, s): ObjRelease s
    ObjRelease p
End Sub

' B: what the control wrote itself, as a stream or as a file of OLE's.
Private Sub LoadBytes(ByRef B As Variant)
    Dim d() As Byte, p As LongLong, s As LongLong, hr As Long, n As LongLong
    d = B
    n = UBound(d) + 1
    hr = -1
    If n >= 8 Then
        If MemLongLong(VarPtr(d(0))) = &HE11AB1A1E011CFD0^ Then
            p = Asked(&H10A^, TAIL)
            If p <> 0 Then
                s = OleStorage(VarPtr(d(0)), n)
                If s <> 0 Then hr = ComCall(p, 6, s): ObjRelease s
                ObjRelease p
            End If
        End If
    End If
    If hr < 0 And n > 0 Then
        p = Asked(&H101B4E077FD52380^, &H13C72E2B00082DAE^)
        If p = 0 Then p = Asked(&H109^, TAIL)                               ' IPersistStream
        If p <> 0 Then
            s = OleStream(VarPtr(d(0)), n)
            If s <> 0 Then hr = ComCall(p, 5, s): ObjRelease s
            ObjRelease p
        End If
    End If
    If hr < 0 Then StartFresh
End Sub

Private Function Itself() As Object
    If mDisp = 0 Then ObjAddRef mObj: MemLongLong(VarPtr(Itself)) = mObj: Exit Function
    ObjAddRef mDisp
    MemLongLong(VarPtr(Itself)) = mDisp
End Function

' From now on its events reach the program. (One without the events that its library tells of has none.)
Private Sub Join1()
    On Error GoTo None
    [@join] Itself()
None:
    On Error GoTo 0
    If [@Handled]("VBControlExtender", "ObjectEvent") Then mTeller = TellerNew(ObjPtr(Me), mObj)
End Sub

Private Sub Part1()
    Dim o As Object
    If mTeller <> 0 Then TellerEnd mTeller: mTeller = 0
    On Error Resume Next
    [@join] o
End Sub

' Its form's window is about to go.
Friend Sub Closing()
    Dim p As LongLong, hr As Long
    If mMade Then
        mMade = False
        If mNote <> 0 Then hr = ComCall(NoteProc, -1, mNote): mNote = 0
        Part1
        If mPlace <> 0 Then
            p = mPlace
            ObjAddRef p
            hr = ComCall(p, 5)                                              ' InPlaceDeactivate
            ObjRelease p
        End If
        If mOle <> 0 Then hr = ComCall(mOle, 6, 1): hr = ComCall(mOle, 3, 0)
        SiteEnd mSite
        mSite = 0
        LetGo mBare: LetGo mView: mGlass = False
        LetGo mAct: LetGo mPlace: LetGo mFace: LetGo mCtl: LetGo mOle: LetGo mDisp: LetGo mObj
    End If
    DropWindow
End Sub

Private Sub Class_Terminate()
    Closing
End Sub

' ---------------------------------------------------------------- the control in its place

Private Sub PutRect(R() As Long)
    R(0) = 0: R(1) = 0: R(2) = ToPixels(TwipsWidth): R(3) = ToPixels(TwipsHeight)
End Sub

Private Function DoVerb(ByVal Verb As Long, ByVal Msg As LongLong) As Long
    Dim r(0 To 3) As Long
    PutRect r
    DoVerb = ComCall(mOle, 11, Verb, Msg, mSite, 0, Handle, VarPtr(r(0)))
End Function

' The control's own verb opens them; else Windows' dialog does, with the pages that the control names.
Public Sub ShowPropertyPages()
    Ready
    PagesOver TopWindowOf(Handle)
End Sub

Friend Sub PagesOver(ByVal Owner As LongLong)
    If mOle <> 0 Then If DoVerb(-7, 0) >= 0 Then Exit Sub
    If mObj = 0 Then RaiseNumber 438
    If OlePages(mObj, Owner, OwnName) <> 0 Then RaiseNumber 438
End Sub

' All that is in the stream S.
Private Function BytesIn(ByVal S As LongLong, B() As Byte) As Boolean
    Dim n As LongLong, got As Long, rc As Long
    If ComCall(S, 5, 0, 2, VarPtr(n)) < 0 Or n <= 0 Then Exit Function          ' Seek to the end
    rc = ComCall(S, 5, 0, 0, 0)
    ReDim B(0 To n - 1)
    If ComCall(S, 3, VarPtr(B(0)), n, VarPtr(got)) >= 0 Then BytesIn = (got = n)
End Function

' What the control writes of itself, by name (IPersistPropertyBag); else all of it as bytes.
Friend Sub WriteInto(ByVal Bag As LiveBag)
    Dim p As LongLong, s As LongLong, hr As Long, b() As Byte
    hr = -1
    p = Asked(&H11CE42CB37D84F60^, &H51B84B00AA003581^)
    If p <> 0 Then
        s = BagNew(Bag)
        hr = ComCall(p, 6, s, 1, 0)
        ObjRelease s
        ObjRelease p
    End If
    If hr >= 0 Then Exit Sub
    p = Asked(&H101B4E077FD52380^, &H13C72E2B00082DAE^)
    If p = 0 Then p = Asked(&H109^, TAIL)
    If p = 0 Then RaiseNumber 330
    s = OleStream(0, 0)
    If s <> 0 Then
        hr = ComCall(p, 6, s, 1)
        If hr >= 0 Then If BytesIn(s, b) Then Bag.WriteProperty "OleObjectBlob", b
        ObjRelease s
    End If
    ObjRelease p
End Sub

Private Sub Activate()
    If mOle = 0 Or mPlace <> 0 Or IsHidden Then Exit Sub
    If DoVerb(-5, 0) < 0 And mPlace = 0 Then If DoVerb(-1, 0) < 0 Then Exit Sub
End Sub

' It says that it is active in place now, or not any more; NoWindow: in this window, and not one of its own.
Friend Sub NowInPlace(ByVal IsIn As Boolean, Optional ByVal NoWindow As Boolean)
    LetGo mPlace: LetGo mBare: LetGo mView
    mSeesAll = False: mMouseIn = False
    If IsIn And mObj <> 0 Then mPlace = Asked(&H113^, TAIL)
    If IsIn And NoWindow And mObj <> 0 Then
        mBare = Asked(&H101B5EF41C2056CC^, &H293B3E00AA00C88B^)
        mView = Asked(&H11CE0C963AF24292^, &HB80A6000AA00CFA0^)
        If mView <> 0 Then mSeesAll = True Else mView = Asked(&H10D^, TAIL)
    End If
    LookThrough
    If Handle <> 0 Then Spoil 0, True
End Sub

' Does what is behind it show?
Private Sub LookThrough()
    Dim status As Long, glass As Boolean, x As LongLong
    If mBare <> 0 Then
        If mSeesAll Then If ComCall(mView, 11, VarPtr(status)) < 0 Then status = 0
        glass = (status And 1) = 0                                          ' VIEWSTATUS_OPAQUE
    End If
    If glass = mGlass Or Handle = 0 Then Exit Sub
    mGlass = glass
    If glass Then SeeThroughs = True
    x = Win32.GetWindowLongPtrW(Handle, -20) And Not 32
    If glass Then x = x Or 32                                               ' WS_EX_TRANSPARENT
    Win32.SetWindowLongPtrW Handle, -20, x
End Sub

Private Function Box() As Visual
    Set Box = VisualAt(BoxAddress)
End Function

Friend Property Get IsBareIn() As Boolean
    IsBareIn = (mBare <> 0)
End Property

' It wants its area at R (0: all of it) painted again.
Friend Sub Stale(ByVal R As LongLong)
    LookThrough
    Spoil R, True
End Sub

' It wants the focus for one of its parts, or no more.
Friend Sub WantsFocus(ByVal Wanted As Boolean)
    Dim was As Boolean
    If Handle = 0 Then Exit Sub
    If Not Wanted Then Exit Sub
    was = mGoing
    mGoing = True
    If Win32.GetFocus() <> Handle Then Win32.SetFocus Handle
    mGoing = was
End Sub

' The area at R of this window, 4 bytes for a pixel, at Bits: fetched, or drawn (on Linux, OleAut.OleDcShared).
Friend Sub Pixels(ByVal Bits As LongLong, ByVal R As LongLong, ByVal Puts As Boolean)
    Dim s As Shadow, dc As LongLong
    Set s = New Shadow
    s.Start MemLong(R + 8) - MemLong(R), MemLong(R + 12) - MemLong(R + 4)
    If Puts Then s.Take Bits
    dc = Win32.GetDC(Handle)
    If Puts Then s.Give dc, MemLong(R), MemLong(R + 4) Else s.Fetch dc, MemLong(R), MemLong(R + 4)
    Win32.ReleaseDC Handle, dc
    If Not Puts Then MemCopy Bits, s.Bits, CLngLng(s.Wide) * s.High * 4
End Sub

Private Sub DrawBare(ByVal Dc As LongLong)
    Dim r(0 To 3) As Long, hr As Long, s As Shadow
    PutRect r
    If r(2) <= 0 Or r(3) <= 0 Then Exit Sub
    If OleDcShared() Then
        hr = ComCall(mView, 3, 1, -1, 0, 0, 0, Dc, VarPtr(r(0)), 0, 0, 0)
    ElseIf mSeesAll Then
        Set s = New Shadow
        s.Start r(2), r(3)
        s.Fetch Dc, 0, 0
        hr = ComCall(mView, 15, s.Bits, r(2), r(3))
        s.Give Dc, 0, 0
    End If
End Sub

' A message for it. False: it has no use for that.
Private Function Pass(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong, ByRef Result As LongPtr) As Boolean
    Dim p As LongLong
    p = mBare
    If p = 0 Then Exit Function
    ObjAddRef p
    Pass = (ComCall(p, 9, Msg, W, L, VarPtr(Result)) = 0)
    ObjRelease p
End Function

' What this window gets while the control has none.
Private Function BareMessage(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong, ByRef Result As LongPtr, ByRef Done As Boolean) As Boolean
    BareMessage = True
    Select Case Msg
    Case 20: Result = 1: Done = True                                        ' WM_ERASEBKGND
    Case 132                                                                ' WM_NCHITTEST
        If mGlass Then If Not TakesHit(Me, L, Box()) Then Result = -1: Done = True
    Case 70: If mGlass Then MemLong(L + 32) = MemLong(L + 32) Or 256        ' WM_WINDOWPOSCHANGING: SWP_NOCOPYBITS
    Case 71: If mGlass Then If (MemLong(L + 32) And 3) <> 3 Then Spoil 0, True          ' WM_WINDOWPOSCHANGED
    Case 512 To 521, 523 To 525
        If FormOf() Is Nothing Then Exit Function
        TipMouse Handle, ObjPtr(Me), TipText, Msg, W, L
        If Msg = 512 And Not mMouseIn Then mMouseIn = True: AskLeave Handle
        If Msg = 513 Or Msg = 516 Or Msg = 519 Then If Not FormOf().MayLeave(Me) Then Done = True: Exit Function
        Done = Pass(Msg, W, L, Result)
        If Handle = 0 Then Done = True
    Case 675
        mMouseIn = False
        Done = Pass(Msg, W, L, Result)
    Case 8, 31, 32, 83, 123, 135, 256 To 265, 269 To 271, 522, 526, 533, 673
        Done = Pass(Msg, W, L, Result)
        If Handle = 0 Then Done = True
    Case Else: BareMessage = False
    End Select
End Function

Friend Sub TakeActive(ByVal P As LongLong)
    If P <> 0 Then ObjAddRef P
    LetGo mAct
    mAct = P
End Sub

' The size that the form gives it.
Private Sub TellSize()
    Dim size(0 To 1) As Long, w As Long, h As Long, r(0 To 3) As Long, hr As Long
    If mOle = 0 Then Exit Sub
    w = ToPixels(TwipsWidth): h = ToPixels(TwipsHeight)
    If w = mWide And h = mHigh Then Exit Sub
    mWide = w: mHigh = h
    size(0) = ToMetric(w): size(1) = ToMetric(h)
    If ComCall(mOle, 17, 1, VarPtr(size(0))) < 0 Then
        ' (one that has only a size of its own)
        If ComCall(mOle, 18, 1, VarPtr(size(0))) >= 0 Then
            w = FromMetric(size(0)): h = FromMetric(size(1))
            If w > 0 And h > 0 And (w <> mWide Or h <> mHigh) Then mWide = w: mHigh = h: PutSize TwipsLeft, TwipsTop, ToTwips(w), ToTwips(h)
        End If
    End If
    PutRect r
    If mPlace <> 0 Then hr = ComCall(mPlace, 7, VarPtr(r(0)), VarPtr(r(0)))
End Sub

' It wants to be at R, in the pixels of its window here.
Friend Sub WantsPlace(ByVal R As LongLong)
    Dim w As Long, h As Long, hr As Long, now1(0 To 3) As Long
    w = MemLong(R + 8) - MemLong(R): h = MemLong(R + 12) - MemLong(R + 4)
    If w < 0 Or h < 0 Then Exit Sub
    mWide = w: mHigh = h
    PutSize TwipsLeft + ToTwips(MemLong(R)), TwipsTop + ToTwips(MemLong(R + 4)), ToTwips(w), ToTwips(h)
    PutRect now1
    If mPlace <> 0 Then hr = ComCall(mPlace, 7, VarPtr(now1(0)), VarPtr(now1(0)))
End Sub

Friend Sub PlaceChanged()
    PutWindow ToPixels(TwipsHeight)
    TellSize
End Sub

Friend Sub ShownChanged()
    Dim hr As Long
    If mOle = 0 Or Handle = 0 Or IsHidden Then Exit Sub
    PutShown
    If Not mOurs Then Exit Sub
    If OwnShown Then
        If FormObject(FormAddress).WasShown Then Appear
    ElseIf mPlace <> 0 Then
        hr = DoVerb(-3, 0)
    End If
End Sub

Friend Sub Appear()
    If mOle = 0 Or Not OwnShown Then Exit Sub
    Activate
End Sub

Friend Sub Appeared()
End Sub

Friend Sub Disappear()
End Sub

Private Sub PaintIt()
    Dim ps(0 To 8) As LongLong, dc As LongLong, v As LongLong, r(0 To 3) As Long, hr As Long, k As Long
    If mGlass Then PaintUnder Me
    dc = Win32.BeginPaint(Handle, VarPtr(ps(0)))
    If mBare <> 0 And mView <> 0 Then
        For k = 0 To 3: r(k) = MemLong(VarPtr(ps(0)) + 12 + 4 * k): Next    ' rcPaint
        DrawBare dc
        Win32.EndPaint Handle, VarPtr(ps(0))
        If SeeThroughs Then PaintOver Me, r
        Exit Sub
    End If
    If mPlace = 0 And mObj <> 0 And Not mOurs Then
        v = Asked(&H10D^, TAIL)                                             ' IViewObject
        If v <> 0 Then
            PutRect r
            hr = ComCall(v, 3, 1, -1, 0, 0, 0, dc, VarPtr(r(0)), 0, 0, 0)
            ObjRelease v
        End If
    End If
    Win32.EndPaint Handle, VarPtr(ps(0))
End Sub

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    If mBare <> 0 Then If BareMessage(Msg, W, L, Result, OnMessage) Then Exit Function
    Select Case Msg
    Case 15                                                                 ' WM_PAINT
        PaintIt
        OnMessage = True
    Case 7                                                                  ' WM_SETFOCUS
        OnMessage = NativeMessage(Msg, W, L, Result)
        If Not mGoing Then GoInside 0
        If mBare <> 0 And Win32.GetFocus() = Handle Then Pass Msg, W, L, Result
    Case ShapeCode                                                          ' (Carrier.PutShape)
        ShapeWindow Handle, W, L, mRegion
        Result = 1: OnMessage = True
    Case 132                                                                ' WM_NCHITTEST: HTTRANSPARENT where the control does not want it
        If mRegion <> 0 Then Result = -1: OnMessage = True Else OnMessage = NativeMessage(Msg, W, L, Result)
    Case 513                                                                ' WM_LBUTTONDOWN: only while it is not active
        If FormOf().MayLeave(Me) And CanFocus() Then GoInside 0
        OnMessage = True
    Case Else
        OnMessage = NativeMessage(Msg, W, L, Result)
    End Select
End Function

' ---------------------------------------------------------------- the focus

' The window at H is in it.
Friend Function Holds1(ByVal H As LongLong) As Boolean
    If Handle <> 0 And H <> 0 And H <> Handle Then Holds1 = Win32.IsChild(Handle, H) <> 0
End Function

' Msg: the key that brought the focus, or 0.
Private Sub GoInside(ByVal Msg As LongLong)
    Dim h As LongLong, hr As Long
    If mOle = 0 Or Handle = 0 Or mGoing Then Exit Sub
    mGoing = True
    hr = DoVerb(-4, Msg)                                                    ' OLEIVERB_UIACTIVATE
    If Handle <> 0 And mPlace <> 0 Then
        If Not Holds1(Win32.GetFocus()) Then
            If ComCall(mPlace, 3, VarPtr(h)) >= 0 And h <> 0 Then Win32.SetFocus h
        End If
        If Not Holds1(Win32.GetFocus()) Then Win32.SetFocus Handle
    End If
    mGoing = False
End Sub

' The focus is inside it.
Friend Sub FocusIn()
    Dim f As Form
    Set f = FormOf()
    If f Is Nothing Or Handle = 0 Then Exit Sub
    If FocusHolder() = ObjPtr(Me) Then Exit Sub
    f.FocusOn Me
    FocusCame Handle
End Sub

Friend Sub RaiseLostFocus()
    Dim hr As Long
    If mPlace <> 0 And mAct <> 0 Then hr = ComCall(mPlace, 6)               ' UIDeactivate
    RaiseEvent LostFocus
End Sub

Friend Sub Enter(ByVal Back As Boolean)
    Dim m(0 To 5) As LongLong
    m(0) = Handle: MemLong(VarPtr(m(1))) = 256: m(2) = 9
    If Back Then m(3) = 1
    GoInside VarPtr(m(0))
End Sub

Friend Function CanFocus() As Boolean
    If mOle <> 0 And (mMisc And &H4400) = 0 Then CanFocus = IsOpen()        ' (OLEMISC_NOUIACTIVATE)
End Function

Friend Function HasFocus() As Boolean
    Dim h As LongLong
    If Handle = 0 Then Exit Function
    h = Win32.GetFocus()
    HasFocus = (h = Handle) Or Holds1(h)
End Function

Friend Property Get TakesTab() As Boolean
    TakesTab = Not IsHidden
End Property

' Its own Enabled, if it has that.
Friend Property Get IsOn() As Boolean
    Dim v(0 To 2) As LongLong, none(0 To 2) As LongLong, g As Guid
    IsOn = True
    If mDisp = 0 Then Exit Property
    If ComCall(mDisp, 6, -514, VarPtr(g), SysTextLcid(), 2, VarPtr(none(0)), VarPtr(v(0)), 0, 0) < 0 Then Exit Property
    If (v(0) And 65535) = vbBoolean Then IsOn = (v(1) And 65535) <> 0
    ValueDrop VarPtr(v(0))
End Property

' ---------------------------------------------------------------- the keys

' The control has the focus and gets the message Msg before the form does. True: that was for it.
Friend Function TakesKey(ByVal Msg As LongLong) As Boolean
    Dim p As LongLong
    If mAct <> 0 Then
        p = mAct
        ObjAddRef p
    ElseIf mObj <> 0 Then
        p = Asked(&H117^, TAIL)
    End If
    If p = 0 Then Exit Function
    TakesKey = (ComCall(p, 5, Msg) = 0)
    ObjRelease p
End Function

Private Function Info(I() As LongLong) As Boolean
    ReDim I(0 To 2)
    I(0) = 24
    If mCtl <> 0 Then Info = ComCall(mCtl, 3, VarPtr(I(0))) >= 0
End Function

Friend Function KeepsKey(ByVal Key As Long) As Boolean
    Dim i() As LongLong, code As LongLong, flags As Long
    If Info(i) Then flags = MemLong(VarPtr(i(2)) + 4)
    code = Win32.SendMessageW(Win32.GetFocus(), 135, Key, 0)                ' WM_GETDLGCODE
    Select Case Key
    Case 9: KeepsKey = (code And 6) <> 0
    Case 13: KeepsKey = (flags And 1) <> 0 Or (code And 4) <> 0
    Case 27: KeepsKey = (flags And 2) <> 0
    End Select
End Function

Friend Property Get ArrowsMove() As Boolean
End Property

Friend Function HasLetter(ByVal Letter As Long) As Boolean
    Dim i() As LongLong, n As Long, a() As Integer, k As Long, key As Long
    If Not Info(i) Then Exit Function
    n = i(2) And 65535
    If n = 0 Or i(1) = 0 Then Exit Function
    ReDim a(0 To 3 * n - 1)
    n = Win32.CopyAcceleratorTableW(i(1), VarPtr(a(0)), n)
    For k = 0 To n - 1
        key = a(3 * k + 1) And 65535
        If (a(3 * k) And 1) = 0 Then key = AscW(UCase$(ChrW$(key)))
        If key = Letter Then HasLetter = True: Exit Function
    Next
End Function

Private Sub Mnemonic(ByVal What As Long, ByVal Key As Long, ByVal L As LongLong)
    Dim m(0 To 5) As LongLong, hr As Long
    If mCtl = 0 Then Exit Sub
    m(0) = Handle: MemLong(VarPtr(m(1))) = What: m(2) = Key: m(3) = L
    hr = ComCall(mCtl, 4, VarPtr(m(0)))
End Sub

Friend Sub AccessPressed(ByVal Alone As Boolean)
    Mnemonic 260, AccessNow, &H20000001
End Sub

Friend Property Get ActsAsButton() As Boolean
    ActsAsButton = (mMisc And &H1000) <> 0
End Property

Friend Property Get MayAlign() As Boolean
    MayAlign = (mMisc And &H8000&) <> 0
End Property

Friend Property Get TakesEnter() As Boolean
    TakesEnter = ActsAsButton
End Property

Friend Sub Press()
    Mnemonic 256, 13, 1
End Sub

Friend Sub PressCancel()
    Mnemonic 256, 27, 1
End Sub

' ---------------------------------------------------------------- the form tells it, and it tells the form

Friend Sub TellAmbient(ByVal Name As String)
    Dim hr As Long, id As Long
    Select Case Name
    Case "BackColor": id = -701
    Case "ForeColor": id = -704
    Case "Font": id = -703
    Case "ScaleUnits": id = -707
    Case "RightToLeft": id = -732
    Case "DisplayAsDefault": id = -713
    Case Else: Exit Sub
    End Select
    If mCtl <> 0 Then hr = ComCall(mCtl, 5, id)
End Sub

Friend Sub AmbientChanged(ByVal Name As String)
    If mCtl <> 0 Then If FormObject(FormAddress).TellsAmbient Then TellAmbient Name
End Sub

' The ambient property Id. False: there is none.
Friend Function Ambient(ByVal Id As Long, ByRef Value As Variant) As Boolean
    Dim f As Form
    Set f = FormObject(FormAddress)
    If f Is Nothing Then Exit Function
    Ambient = True
    Select Case Id
    Case -701: Value = f.OwnBack
    Case -702
        Value = Name
        If ElementIndex >= 0 Then Value = Value & "(" & ElementIndex & ")"
    Case -703: Set Value = f.OwnFont
    Case -704: Value = f.OwnFore
    Case -705: Value = SysTextLcid()
    Case -707: Value = f.Told(Id, Choose(Around().Mode + 1, "User", "Twip", "Point", "Pixel", "Character", "Inch", "Millimeter", "Centimeter"))
    Case -708: Value = 0
    Case -709: Value = f.Told(Id, True)
    Case -706, -714, -715: Value = True
    Case -710, -711, -712: Value = False
    Case -713: Value = IsThick
    Case -732: Value = f.RightToLeft
    Case Else: Ambient = False
    End Select
End Function

' ---------------------------------------------------------------- what the form asks and a UserControl would decide

Friend Property Get SeesThrough() As Boolean
    SeesThrough = mGlass
End Property

Friend Property Get NeedsWindow() As Boolean
    NeedsWindow = True
End Property

Friend Sub Spoil(ByVal R As LongLong, ByVal Back As Boolean, Optional ByVal Kids As Boolean)
    If mBare = 0 Or Handle = 0 Then Exit Sub
    If mGlass Then SpoilBehind Handle, R, Box() Else Win32.InvalidateRect Handle, R, 0
End Sub

Friend Sub UpdateNow()
    If Handle = 0 Then Exit Sub
    If mGlass Then Box().UpdateNow
    Win32.UpdateWindow Handle
End Sub

Friend Function HitAt(ByVal X As Long, ByVal Y As Long) As Long
    Dim r(0 To 3) As Long, p As LongLong, v As LongLong
    HitAt = 3
    If mBare = 0 Or Not mSeesAll Then Exit Function
    PutRect r
    MemLong(VarPtr(p)) = X: MemLong(VarPtr(p) + 4) = Y
    v = mView
    ObjAddRef v
    If ComCall(v, 12, 1, VarPtr(r(0)), p, 0, VarPtr(HitAt)) < 0 Then HitAt = 3
    ObjRelease v
End Function

Friend Property Get IsContainer() As Boolean
End Property

Friend Sub BoxGone(ByVal Address As LongLong)
End Sub

Friend Function BoxUnder(ByVal X As Long, ByVal Y As Long) As Control
End Function

Friend Function MouseX(ByVal Pixels As Long) As Single
    MouseX = ToTwips(Pixels)
End Function

Friend Function MouseY(ByVal Pixels As Long) As Single
    MouseY = ToTwips(Pixels)
End Function

Friend Function RaiseValidate() As Boolean
    RaiseValidate = AskValidate()
End Function

' ---------------------------------------------------------------- the members

Public Property Get Object() As Object
    Ready
    If mObj = 0 Then RaiseNumber 91
    Set Object = Itself()
End Property

' The control itself, borrowed, for members that only it has (Hosts.InsideOfHost).
Friend Property Get FarObject() As LongLong
    FarObject = mDisp
End Property

' The control as the interface Iid, counted, or 0.
Friend Function FarFace(ByVal Iid As LongLong) As LongLong
    If mObj <> 0 Then FarFace = SysComQuery(mObj, Iid)
End Function
