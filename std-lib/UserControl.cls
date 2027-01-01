VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "UserControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's UserControl (vb6-lang/23-components.md "UserControl"; compiler/DESIGN.md "UserControls"). The class of a .ctl extends it. It is a form
' without a title that stands on another form, or on another UserControl; its form sees a VBControlExtender.
Option Explicit
Inherits Form
Hides NegotiateMenus ClientHeight ClientLeft ClientTop ClientWidth
Hides Load Unload QueryUnload Activate Deactivate Move SizeMoveBegin SizeMoveEnd Sizing MenuOpen MenuClose AppCommand DataReceived DpiChanged
Hides Icon Caption Left Top ControlBox MinButton MaxButton Moveable ShowInTaskbar StartUpPosition WindowState Visible LinkTopic LinkMode
Hides WhatsThisButton WhatsThisHelp WhatsThisMode Show Hide PrintForm ZOrder HelpContextID MDIChild

Public Event Initialize()
Public Event InitProperties()
Public Event ReadProperties(PropBag As PropertyBag)
Public Event WriteProperties(PropBag As PropertyBag)
Public Event Show()
Public Event Hide()
Public Event EnterFocus()
Public Event ExitFocus()
Public Event AccessKeyPress(KeyAscii As Integer)
Public Event AmbientChanged(PropertyName As String)
Public Event HitTest(X As Single, Y As Single, HitResult As Integer)
Public Event AsyncReadProgress(AsyncProp As AsyncProperty)
Public Event AsyncReadComplete(AsyncProp As AsyncProperty)
Public Event GetDataMember(DataMember As String, Data As Object)

Private mOuter As LongLong        ' what its form sees of it (VBControlExtender), from the end of Initialize on: only then events reach the form
Private mSite As LongLong         ' the same from the start on
Private mParent As LongLong       ' the window that it stands on
Private mAmbient As AmbientProperties
Private mEdge As Long             ' BorderStyle
Private mKeys As String           ' AccessKeys
Private mSolid As Long            ' BackStyle
Private mFocusable As Boolean     ' CanGetFocus
Private mHolds As Boolean         ' ControlContainer
Private mForwards As Boolean      ' ForwardFocus
Private mAligns As Boolean        ' Alignable
Private mPresses As Boolean       ' DefaultCancel
Private mUnseen As Boolean        ' InvisibleAtRuntime
Private mWindowless As Boolean
Private mMaskColor As Long
Private mMask As StdPicture
Private mClipping As Long         ' ClipBehavior
Private mHitting As Long          ' HitBehavior
Private mShape As SeeThrough      ' with BackStyle 0
Private mShadow As Shadow         ' what is drawn outside Paint while it has no window in its container (FormData.BareAsks)
Private mPages() As String        ' PropertyPages
Private mPageCount As Long
Private mLooks As String          ' for the standard ones among them
Private mMaps As String
Private mReads As Collection      ' its transfers (Downloads.bas)
Private mSourcing As Boolean      ' DataSourceBehavior is not 0
Private mPart As SourcePart
Private mBindable As String       ' its bindable properties
Private mCarrier As Form          ' of an ActiveX control that another program has: the form it is on (Carrier.cls)

' ---------------------------------------------------------------- for std-lib: its life

Private Function Site() As VBControlExtender
    Set Site = ControlAt(mSite)
End Function

' Site is what the form sees of it, Window what it stands on. Initialize runs.
Friend Sub Start(ByVal Site As LongLong, ByVal Window As LongLong)
    mSite = Site
    If ProjectCarried Then CarryIn ObjPtr(Me), Site
    mParent = Window
    LoadInside
End Sub

' The rest of its life can begin: Extender and Ambient are there, and the form gets its events.
Friend Sub Join()
    mOuter = mSite
    If mHolds Then Carries = mSite
End Sub

' And they are gone.
Friend Sub Part()
    mOuter = 0
    If ProjectCarried Then CarryIn ObjPtr(Me), 0
End Sub

Friend Property Get CarriedBy() As Form
    Set CarriedBy = mCarrier
End Property

Friend Property Set CarriedBy(ByVal NewCarrier As Form)
    Set mCarrier = NewCarrier
End Property

Private Sub Class_Terminate()
    If Not mCarrier Is Nothing Then Site.InsideGone
    If Not mAmbient Is Nothing Then mAmbient.Orphan
    HaltReads
    If IsLoaded Then TearDown
    If Not mCarrier Is Nothing Then mCarrier.TearDown: Set mCarrier = Nothing
End Sub

Private Sub HaltReads()
    If Not mReads Is Nothing Then Win32.CallWindowProcW DownloadProc, ObjPtr(Me), 0, 0, 0
End Sub

Friend Property Get Reads() As Collection
    If mReads Is Nothing Then Set mReads = New Collection
    Set Reads = mReads
End Property

Friend Sub RaiseProgress(ByVal Property_ As AsyncProperty)
    RaiseEvent AsyncReadProgress(Property_)
End Sub

Friend Sub RaiseComplete(ByVal Property_ As AsyncProperty)
    RaiseEvent AsyncReadComplete(Property_)
End Sub

Friend Sub Ready()
    If Not IsLoaded Then FormError 364
End Sub

Friend Sub ResetMore()
    mEdge = 0: mKeys = "": mSolid = 1: mFocusable = True: mHolds = False: mForwards = False: mAligns = False: mPresses = False: mUnseen = False
    mWindowless = False: mMaskColor = vbButtonFace: Set mMask = Nothing: mClipping = 1: mHitting = 1
End Sub

Friend Sub Enlist()
End Sub

Friend Sub Begins()
    HoldSize
    RaiseEvent Initialize
End Sub

Friend Sub RaiseInit()
    RaiseEvent InitProperties
End Sub

Friend Sub RaiseRead(ByVal Bag As PropertyBag)
    RaiseEvent ReadProperties(Bag)
End Sub

Friend Sub RaiseWrite(ByVal Bag As PropertyBag)
    RaiseEvent WriteProperties(Bag)
End Sub

Friend Sub RaiseShow()
    RaiseEvent Show
End Sub

Friend Sub RaiseHide()
    RaiseEvent Hide
End Sub

Friend Sub RaiseEnter()
    RaiseEvent EnterFocus
End Sub

Friend Sub RaiseExit()
    RaiseEvent ExitFocus
End Sub

Friend Sub RaiseAccess(ByVal Key As Integer)
    RaiseEvent AccessKeyPress(Key)
End Sub

Friend Sub RaiseAmbient(ByVal Name As String)
    RaiseEvent AmbientChanged(Name)
End Sub

' ---------------------------------------------------------------- its window

Private Sub Frame(ByRef Style As Long, ByRef Ex As Long)
    Style = 0: Ex = 0
    If mSolid = 0 Then Ex = 32                                    ' WS_EX_TRANSPARENT: what is behind it is painted under it
    If mEdge = 0 Then Exit Sub
    If OwnAppearance = 1 Then Ex = Ex Or 512 Else Style = &H800000      ' WS_EX_CLIENTEDGE, WS_BORDER
End Sub

Friend Function Styles() As Long
    Dim s As Long, x As Long
    Frame s, x
    Styles = &H46000000 Or s                                      ' WS_CHILD, WS_CLIPSIBLINGS, WS_CLIPCHILDREN
End Function

Friend Function ExStyles() As Long
    Dim s As Long
    Frame s, ExStyles
End Function

Friend Sub AppearanceChanged()
    If Handle = 0 Then Exit Sub
    Win32.SetWindowLongPtrW Handle, -16, (Win32.GetWindowLongPtrW(Handle, -16) And Not &H800000) Or (Styles() And &H800000)
    Win32.SetWindowLongPtrW Handle, -20, ExStyles()
    Win32.SetWindowPos Handle, 0, 0, 0, 0, 0, 55                  ' SWP_FRAMECHANGED and nothing else
End Sub

Friend Function ParentNow() As LongLong
    ParentNow = mParent
End Function

Friend Property Get HasOwnBar() As Boolean
End Property

Friend Sub PutBar(ByVal Bar As LongLong)
End Sub

Friend Function BarShown() As MenuBar
    Set BarShown = RealForm.BarShown()
End Function

Friend Sub ImageSize(ByRef Wide As Long, ByRef High As Long)
    Dim r(0 To 3) As Long
    If Handle <> 0 Then Win32.GetClientRect Handle, VarPtr(r(0))
    Wide = IIf(r(2) < 1, 1, r(2)): High = IIf(r(3) < 1, 1, r(3))
End Sub

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim f As Form, ps(0 To 8) As LongLong
    If mSolid = 0 Then
        Select Case Msg
        Case 132                                   ' WM_NCHITTEST
            If Not TakesHit(Me, L, Box()) Then Result = -1: OnMessage = True: Exit Function         ' HTTRANSPARENT
        Case 20                                    ' WM_ERASEBKGND
            Result = 1: OnMessage = True: Exit Function
        Case 70: MemLong(L + 32) = MemLong(L + 32) Or 256                                           ' WM_WINDOWPOSCHANGING: SWP_NOCOPYBITS
        Case 71: If (MemLong(L + 32) And 3) <> 3 Then Spoil 0, True                                 ' WM_WINDOWPOSCHANGED
        End Select
    End If
    If [@Handled]("@CARRY", "") Then
        If Shapeds > 0 And Msg = 15 And mSolid = 0 Then
            Set f = ShapedFormOf(Me)
            If Not f Is Nothing Then
                Win32.BeginPaint Handle, VarPtr(ps(0)): Win32.EndPaint Handle, VarPtr(ps(0))
                f.Reshape False
                f.Reshape True
                OnMessage = True
                Exit Function
            End If
        End If
    End If
    If [@Handled]("@CARRY", "") Then If Bares > 0 And Msg = 71 Then If Not BareFormOf(Me) Is Nothing Then BareFormOf(Me).Bare BareSpoil, 0, 0     ' WM_WINDOWPOSCHANGED
    Select Case Msg
    Case 32772                                     ' WM_APP + 4: see OpenContext
        PutShadow
        OnMessage = True
    Case 5                                         ' WM_SIZE
        Surface.Resized L And 65535, (L \ 65536) And 65535
        OnMessage = FormMessage(Msg, W, L, Result)
    Case 32770                                     ' WM_APP + 2: see VBControlExtender.Appear
        If mOuter <> 0 Then Site.Appeared
        OnMessage = True
    Case 32771                                     ' WM_APP + 3: see Download.Knock
        If Not mReads Is Nothing Then Result = Win32.CallWindowProcW(DownloadProc, ObjPtr(Me), 1, 0, 0)
        OnMessage = True
    Case 130                                       ' WM_NCDESTROY, though somebody still has it: its form is gone
        HaltReads
        If Handle <> 0 Then Handle = 0: TearDown
    Case Else
        OnMessage = FormMessage(Msg, W, L, Result)
    End Select
End Function

Friend Sub EnabledChanged()
    If mSite <> 0 And Handle <> 0 Then ControlAt(mSite).EnabledChanged
End Sub

' ---------------------------------------------------------------- BackStyle 0: what is behind it shows (SeeThrough.cls)

Friend Property Get SeesThrough() As Boolean
    SeesThrough = (mSolid = 0)
End Property

Private Function Box() As Visual
    Set Box = VisualAt(ControlAt(mSite).BoxAddress)
End Function

' It can be drawn by its container and needs no window there: Windowless, without a border, and with nothing on it that has a window.
Friend Property Get MayBeBare() As Boolean
    Dim c As Control
    If Not mWindowless Or mEdge <> 0 Or mHolds Or mUnseen Then Exit Property
    For Each c In Items
        If c.NeedsWindow Then Exit Property
    Next
    MayBeBare = True
End Property

' From now on it is so, or not any more.
Friend Sub GoBare(ByVal Wanted As Boolean)
    Dim c As Control, h As VBControlExtender
    Surface.IsBare = Wanted
    If Not Wanted Then Set mShadow = Nothing
    For Each c In Items
        If TypeOf c Is VBControlExtender Then Set h = c: h.GoBare Wanted
    Next
End Sub

' What was drawn outside Paint goes to the container.
Private Sub PutShadow()
    Dim s As Shadow, f As Form
    If mShadow Is Nothing Then Exit Sub
    Surface.IsBare = True                          ' (its context goes)
    Set s = mShadow
    Set mShadow = Nothing
    Set f = BareFormOf(Me)
    If Not f Is Nothing And Handle <> 0 Then f.Bare BarePut, Handle, ObjPtr(s)
End Sub

Friend Sub PaintNow(ByVal Dc As LongLong)
    PutShadow
    PaintBare Dc
End Sub

Friend Sub HoldMouse(ByVal Wanted As Boolean)
    Dim f As Form
    Set f = BareFormOf(Me)
    If Not f Is Nothing Then f.Bare BareHold, Handle, -CLng(Wanted): Exit Sub
    If Wanted Then Win32.SetCapture Handle Else Win32.ReleaseCapture
End Sub

' What it stands on is painted first.
Friend Sub Spoil(ByVal R As LongLong, ByVal Back As Boolean, Optional ByVal Kids As Boolean)
    Dim f As Form
    If Handle = 0 Then Exit Sub
    If [@Handled]("@CARRY", "") Then
        If Bares > 0 Then
            Set f = BareFormOf(Me)
            If Not f Is Nothing Then
                If Not mShape Is Nothing Then mShape.Unsee
                f.Bare BareSpoil, Handle, R
                Exit Sub
            End If
        End If
    End If
    If mSolid <> 0 Then
        If Kids Then Win32.RedrawWindow Handle, R, 0, 133 Else Win32.InvalidateRect Handle, R, -Back
        Exit Sub
    End If
    mShape.Unsee
    If [@Handled]("@CARRY", "") Then
        If Shapeds > 0 Then
            Set f = ShapedFormOf(Me)
            If Not f Is Nothing Then f.Reshape False: Exit Sub
        End If
    End If
    SpoilBehind Handle, R, Box()
End Sub

Friend Sub UpdateNow()
    Dim f As Form
    If [@Handled]("@CARRY", "") Then
        If Bares > 0 Then
            Set f = BareFormOf(Me)
            If Not f Is Nothing Then f.Bare BareNow, Handle, 0: Exit Sub
        End If
    End If
    If [@Handled]("@CARRY", "") Then
        If Shapeds > 0 Then
            Set f = ShapedFormOf(Me)
            If Not f Is Nothing Then f.Reshape True: Exit Sub
        End If
    End If
    If mSolid = 0 And Handle <> 0 Then Box().UpdateNow
    If Handle <> 0 Then Win32.UpdateWindow Handle
End Sub

Friend Property Get PaintsAll() As Boolean
End Property

' Something about its shape is different.
Private Sub Reshape()
    If mSolid = 0 Then
        SeeThroughs = True
        Set mShape = New SeeThrough
        mShape.Take mMask, mMaskColor
    Else
        Set mShape = Nothing
    End If
    If Not mCarrier Is Nothing Then mCarrier.Reshape False
    If Handle <> 0 Then Win32.InvalidateRect Handle, 0, 1: Spoil 0, True
End Sub

' Its own background is only in the mask. What is in the picture in memory shows where it is not the background.
Friend Sub Beneath(ByVal Dc As LongLong, ByVal Memory As LongLong)
    Dim r(0 To 3) As Long, i As Long
    Win32.GetClientRect Handle, VarPtr(r(0))
    If mShape.Region <> 0 Then
        i = Win32.SaveDC(Dc)
        Win32.SelectClipRgn Dc, mShape.Region
        If Memory = 0 Then Surface.ClearArea Dc, r(2), r(3) Else Win32.BitBlt Dc, 0, 0, r(2), r(3), Memory, 0, 0, &HCC0020
        Win32.RestoreDC Dc, i
    End If
    If Memory <> 0 And Not Clips() Then mShape.Blend Dc, Memory, r(2), r(3), OwnBack
End Sub

Private Function Clips() As Boolean
    If Not mShape Is Nothing Then Clips = (mClipping = 1 And mShape.Region <> 0)
End Function

Friend Sub PaintFace(ByVal Dc As LongLong)
    Dim r(0 To 3) As Long, w As Long, h As Long
    If mSolid <> 0 Then Exit Sub
    If mHitting = 2 Then
        Win32.GetClientRect Handle, VarPtr(r(0))
        mShape.Before Dc, r, r(2), r(3)
    End If
    If Not Surface.AutoRedraw Then Beneath Dc, 0: If Clips() Then Win32.SelectClipRgn Dc, mShape.Region
End Sub

Friend Sub FaceDone(ByVal Dc As LongLong)
    If mSolid <> 0 Then Exit Sub
    If Clips() Then Win32.SelectClipRgn Dc, 0
    If mHitting = 2 Then mShape.After Dc
End Sub

Friend Function OpenContext() As LongLong
    Dim r(0 To 3) As Long, k As Long, f As Form
    Set f = BareFormOf(Me)
    If f Is Nothing Then
        If Not mCarrier Is Nothing Then OpenContext = mCarrier.ShapeDc(0)
        If OpenContext = 0 Then OpenContext = Win32.GetDC(Handle)
    Else
        ' (it is put back when the program waits next, not after each line that is drawn)
        If mShadow Is Nothing Then
            Win32.GetClientRect Handle, VarPtr(r(0))
            Set mShadow = New Shadow
            mShadow.Start r(2), r(3)
            f.Bare BareFetch, Handle, ObjPtr(mShadow)
            k = Win32.PostMessageW(Handle, 32772, 0, 0)
        End If
        OpenContext = mShadow.Dc
    End If
    If mSolid = 0 Then If Clips() Then Win32.SelectClipRgn OpenContext, mShape.Region
End Function

Friend Sub CloseContext(ByVal Dc As LongLong)
    If Clips() Then Win32.SelectClipRgn Dc, 0
    If Not mShadow Is Nothing Then If Dc = mShadow.Dc Then Exit Sub
    If Not mCarrier Is Nothing Then If mCarrier.ShapeDc(Dc) <> 0 Then Exit Sub
    Win32.ReleaseDC Handle, Dc
End Sub

' What it says of a place in it, in pixels: HitResultConstants.
Friend Function HitAt(ByVal X As Long, ByVal Y As Long) As Long
    Dim n As Integer, isIn As Boolean
    If mShape Is Nothing Then HitAt = 3: Exit Function
    If mHitting = 1 Then isIn = mShape.InMask(X, Y)
    If mHitting = 2 Then isIn = mShape.WasPainted(X, Y)
    If mHitting <> 0 And Not isIn Then isIn = Not BoxUnder(X, Y) Is Nothing
    If isIn Then n = 3
    RaiseEvent HitTest(MouseX(X), MouseY(Y), n)
    HitAt = n
End Function

' ---------------------------------------------------------------- its place among the others, focus and keys

Friend Function Host() As Control
    Set Host = ControlAt(mSite)
End Function

Private Function Outside() As Form
    Set Outside = FormObject(ControlAt(mSite).FormAddress)
End Function

' (Hyperlink: only the window of a UserDocument goes somewhere.)
Friend Function Travel(ByVal How As Long, ByVal Target As String) As Boolean
    If mOuter <> 0 Then Travel = Outside().Travel(How, Target)
End Function

' It stands in another window now.
Friend Sub MovedTo(ByVal Window As LongLong)
    mParent = Window
    Win32.SetParent Handle, Window
End Sub

Friend Function RealForm() As Form
    Set RealForm = Outside().RealForm()
End Function

Friend Function TopForm() As Form
    Set TopForm = Outside().TopForm()
End Function

Friend Function StandsOn() As Visual
    Set StandsOn = ControlAt(mSite)
End Function

Friend Property Get TipText() As String
    TipText = ControlAt(mSite).TipText
End Property

' (Of what it is told, what stands on it is told the same where that is no matter of looks: UserMode, UIDead, LocaleID.)
Friend Function Told(ByVal Id As Long, ByVal Otherwise As Variant) As Variant
    If Id = -709 Or Id = -710 Or Id = -705 Then Told = Outside().Told(Id, Otherwise) Else Told = Otherwise
End Function

Friend Property Get HostIsOpen() As Boolean
    HostIsOpen = ControlAt(mSite).IsOpen()
End Property

Friend Function EnterButton() As Control
End Function

Friend Sub FocusHere()
    Outside().FocusOn ControlAt(mSite)
End Sub

' Another control of its form has the focus now.
Friend Sub Forget()
    If FocusedAt <> 0 Then ControlAt(FocusedAt).Leaves
    ForgetControl
    ShowDefaults
End Sub

Friend Function MayLeave(ByVal Target As Control) As Boolean
    If ControlAt(mSite).HasFocus() Then MayLeave = AskLeft(Target) Else MayLeave = Outside().MayLeave(ControlAt(mSite))
End Function

' Validate of what has the focus in it.
Friend Function AskInside() As Boolean
    AskInside = True
    If FocusedAt <> 0 Then AskInside = ControlAt(FocusedAt).RaiseValidate()
End Function

Friend Property Get InsideTakesEnter() As Boolean
    If FocusedAt <> 0 Then InsideTakesEnter = ControlAt(FocusedAt).TakesEnter
End Property

' The mouse goes down on it: what is first on it gets the focus, when nothing there has it.
Friend Function TakesPress() As Boolean
    Dim c As Control
    TakesPress = True
    Set c = ControlAt(mSite)
    If c.HasFocus() Or Not c.CanFocus() Then Exit Function
    TakesPress = Outside().MayLeave(c)
    If TakesPress And Handle <> 0 Then If c.CanFocus() Then c.Enter False
End Function

Friend Function AccessKey(ByVal Letter As Long) As Boolean
    AccessKey = RealForm().AccessKey(Letter)
End Function

Friend Function EnterKey(ByVal From As Visual) As Boolean
    Dim c As Control
    If Not From.TakesEnter Then EnterKey = Outside().EnterKey(ControlAt(mSite)): Exit Function
    Set c = ControlAt(ObjPtr(From))
    If Not c.CanFocus() Then Exit Function
    EnterKey = True
    c.Press
End Function

Friend Function EscKey() As Boolean
    EscKey = Outside().EscKey()
End Function

' ---------------------------------------------------------------- what only the .ctl sets

Friend Property Get CanGetFocus() As Boolean
    CanGetFocus = mFocusable
End Property

Friend Property Let CanGetFocus(ByVal NewValue As Boolean)
    mFocusable = NewValue
End Property

Friend Property Get ControlContainer() As Boolean
    ControlContainer = mHolds
End Property

Friend Property Let ControlContainer(ByVal NewValue As Boolean)
    mHolds = NewValue
End Property

Friend Property Get ForwardFocus() As Boolean
    ForwardFocus = mForwards
End Property

Friend Property Let ForwardFocus(ByVal NewValue As Boolean)
    mForwards = NewValue
End Property

Friend Property Get Alignable() As Boolean
    Alignable = mAligns
End Property

Friend Property Let Alignable(ByVal NewValue As Boolean)
    mAligns = NewValue
End Property

Friend Property Get DefaultCancel() As Boolean
    DefaultCancel = mPresses
End Property

Friend Property Let DefaultCancel(ByVal NewValue As Boolean)
    mPresses = NewValue
End Property

Friend Property Get InvisibleAtRuntime() As Boolean
    InvisibleAtRuntime = mUnseen
End Property

Friend Property Let InvisibleAtRuntime(ByVal NewValue As Boolean)
    mUnseen = NewValue
End Property

Friend Property Let Windowless(ByVal NewValue As Boolean)
    mWindowless = NewValue
End Property

Friend Property Let EditAtDesignTime(ByVal NewValue As Boolean)
End Property

Friend Property Let DataBindingBehavior(ByVal NewValue As Integer)
End Property

Friend Property Let DataSourceBehavior(ByVal NewValue As Integer)
    mSourcing = (NewValue <> 0)
    If mSourcing Then GiversReady
End Property

Friend Property Get GivesData() As Boolean
    GivesData = mSourcing
End Property

Friend Property Get Gives() As SourcePart
    If mPart Is Nothing Then Set mPart = New SourcePart
    Set Gives = mPart
End Property

Friend Function AskMember(ByVal Member As String) As Object
    RaiseEvent GetDataMember(Member, AskMember)
End Function

' What the .ctl says (FormFile.ReadBinds).
Friend Property Get BindNames() As String
    BindNames = mBindable
End Property

Friend Property Let BindNames(ByVal NewNames As String)
    mBindable = NewNames
End Property

' ---------------------------------------------------------------- the members

' What its form sees of it, with the form's own properties of it. Error 398 in Initialize, and when it is gone.
Public Property Get Extender() As Object
    If mOuter = 0 Then FormError 398
    Set Extender = Outside().FarExtender()
    If Extender Is Nothing Then Set Extender = ControlAt(mOuter)
End Property

Public Property Get Ambient() As AmbientProperties
    If mOuter = 0 Then FormError 398
    If mAmbient Is Nothing Then
        Set mAmbient = New AmbientProperties
        mAmbient.Start ObjPtr(Me)
    End If
    Set Ambient = mAmbient
End Property

' (For Ambient.)
Friend Function Around() As VBControlExtender
    If mOuter = 0 Then FormError 398
    Set Around = Site()
End Function

Public Property Get Parent() As Object
    If mOuter = 0 Then FormError 398
    If Outside().IsCarrier Then Set Parent = Outside().FarParent() Else Set Parent = Outside()
End Property

' The controls that the form has put on it (ControlContainer).
Public Property Get ContainedControls() As ContainedControls
    If mOuter = 0 Then FormError 398
    Set ContainedControls = New ContainedControls
    ContainedControls.Start Me
End Property

' Its form and what is on that.
Public Property Get ParentControls() As ParentControls
    If mOuter = 0 Then FormError 398
    Set ParentControls = New ParentControls
    ParentControls.Start Me
End Property

' ---- for its property pages (compiler/DESIGN.md "Property pages")

' What the .ctl says: the names of the pages, and which properties the standard pages show (FormFile.LooksOfCode).
' Maps: "property:page|...", the page that a property has for itself.
Friend Sub PagesAre(ByVal Names As String, ByVal Looks As String, ByVal Maps As String)
    mPages = Split(Names, "|")
    mPageCount = UBound(mPages) + 1
    mLooks = Looks
    mMaps = Maps
End Sub

Friend Function PageOf(ByVal Property_ As String) As String
    Dim k As Long, s As String
    s = "|" & mMaps & "|"
    k = InStr(1, s, "|" & Property_ & ":", vbTextCompare)
    If Property_ = "" Or k = 0 Then Exit Function
    s = Mid$(s, k + Len(Property_) + 2)
    PageOf = Mid$(s, 1, InStr(s, "|") - 1)
End Function

Friend Function PageNames() As String
    Dim i As Long
    For i = 0 To mPageCount - 1
        If mPages(i) <> "" Then PageNames = PageNames & IIf(PageNames = "", "", "|") & mPages(i)
    Next
End Function

Friend Function LooksOf() As String
    LooksOf = mLooks
End Function

' The names of its property pages.
Public Property Get PropertyPages(ByVal Index As Integer) As String
    Ready
    If Index < 0 Then RaiseNumber 9
    If Index < mPageCount Then PropertyPages = mPages(Index)
End Property

Public Property Let PropertyPages(ByVal Index As Integer, ByVal NewName As String)
    Ready
    If Index < 0 Or Index > mPageCount Then RaiseNumber 9
    If Index = mPageCount Then mPageCount = Index + 1: ReDim Preserve mPages(0 To Index)
    mPages(Index) = NewName
End Property

' (A running program: its form always takes its events.)
Public Property Get hWnd() As LongPtr
    Ready
    ' (a container that cannot do without gives it one)
    If mWindowless And mSite <> 0 Then If Outside().IsCarrier Then If Not Outside().IsBare Then hWnd = Handle
    If Not mWindowless Then hWnd = Handle
End Property

Friend Function FirstPalette() As Integer
    FirstPalette = 3
End Function

' The window that it stands on.
Public Property Get ContainerHwnd() As LongPtr
    Ready
    ContainerHwnd = mParent
End Property

Public Property Get EventsFrozen() As Boolean
    If mSite <> 0 Then EventsFrozen = Outside().IsFrozen
End Property

Public Property Get Width() As Single
    Dim r(0 To 3) As Long
    Ready
    Win32.GetWindowRect Handle, VarPtr(r(0))
    Width = ToTwips(r(2) - r(0))
End Property

Public Property Let Width(ByVal NewWidth As Single)
    Ready
    PutArea SizeToPixels(NewWidth), ToPixels(Height)
End Property

Public Property Get Height() As Single
    Dim r(0 To 3) As Long
    Ready
    Win32.GetWindowRect Handle, VarPtr(r(0))
    Height = ToTwips(r(3) - r(1))
End Property

Public Property Let Height(ByVal NewHeight As Single)
    Ready
    PutArea ToPixels(Width), SizeToPixels(NewHeight)
End Property

' Both, in twips.
Public Sub Size(ByVal Width As Single, ByVal Height As Single)
    Ready
    PutArea ToPixels(MoveSize(Width)), ToPixels(MoveSize(Height))
End Sub

Private Sub PutArea(ByVal Wide As Long, ByVal High As Long)
    Dim c As Control
    If mOuter = 0 Then
        Win32.SetWindowPos Handle, 0, 0, 0, Wide, High, 22        ' SWP_NOMOVE, SWP_NOZORDER, SWP_NOACTIVATE
        ReadArea
    Else
        Set c = ControlAt(mSite)
        c.PutSize c.TwipsLeft, c.TwipsTop, ToTwips(Wide), ToTwips(High)
        If Outside().IsCarrier Then Outside().InsideSized c.TwipsWidth, c.TwipsHeight
    End If
End Sub

Public Sub SetFocus()
    If mOuter = 0 Then FormError 398
    ControlAt(mSite).SetFocus
End Sub

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mEdge
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    If NewStyle = mEdge Then Exit Property
    If Not BareFormOf(Me) Is Nothing Then FormError 391
    mEdge = NewStyle
    AppearanceChanged
End Property

' The letters that, with Alt, give it the focus and AccessKeyPress.
Public Property Get AccessKeys() As String
    Ready
    AccessKeys = mKeys
End Property

Public Property Let AccessKeys(ByVal NewKeys As String)
    Ready
    mKeys = NewKeys
    If mOuter <> 0 Then Outside().KeysChanged
End Property

Public Property Get BackStyle() As Integer
    Ready
    BackStyle = mSolid
End Property

Public Property Let BackStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    If NewStyle = mSolid Then Exit Property
    mSolid = NewStyle
    Reshape
    AppearanceChanged
End Property

Public Property Get MaskColor() As Long
    Ready
    MaskColor = mMaskColor
End Property

Public Property Let MaskColor(ByVal NewColor As Long)
    Ready
    CheckColor NewColor
    mMaskColor = NewColor
    If mSolid = 0 Then Reshape
End Property

Public Property Get MaskPicture() As StdPicture
    Ready
    If mMask Is Nothing Then Set mMask = NoPicture()
    Set MaskPicture = mMask
End Property

Public Property Set MaskPicture(ByVal NewPicture As StdPicture)
    Ready
    If NewPicture Is Nothing Then Set mMask = Nothing Else Set mMask = NewPicture.Still()
    If mSolid = 0 Then Reshape
End Property

Public Property Let MaskPicture(ByVal NewPicture As StdPicture)
    Set MaskPicture = NewPicture
End Property

Public Property Get ClipBehavior() As Integer
    Ready
    ClipBehavior = mClipping
End Property

Public Property Let ClipBehavior(ByVal NewValue As Integer)
    Ready
    If NewValue < 0 Or NewValue > 1 Then RaiseNumber 380
    mClipping = NewValue
    If mSolid = 0 Then Spoil 0, True
End Property

Public Property Get HitBehavior() As Integer
    Ready
    HitBehavior = mHitting
End Property

Public Property Let HitBehavior(ByVal NewValue As Integer)
    Ready
    If NewValue < 0 Or NewValue > 2 Then RaiseNumber 380
    mHitting = NewValue
    If mSolid = 0 Then Spoil 0, True
End Property

' Reads a file or gets something from the network: AsyncReadProgress and AsyncReadComplete tell of it. A file is read before AsyncRead ends.
Public Sub AsyncRead(ByVal Target As String, ByVal AsyncType As Long, Optional ByVal PropertyName As Variant, _
    Optional ByVal AsyncReadOptions As Variant)
    Dim name As String, options As Long
    Ready
    If Not IsMissing(PropertyName) Then name = PropertyName
    If Not IsMissing(AsyncReadOptions) Then options = AsyncReadOptions
    ReadAsync Me, Target, AsyncType, name, options
End Sub

Public Sub CancelAsyncRead(Optional ByVal PropertyName As Variant)
    Dim name As String
    Ready
    If Not IsMissing(PropertyName) Then name = PropertyName
    CancelRead Me, name
End Sub

Public Property Get Hyperlink() As Hyperlink
    Ready
    Set Hyperlink = New Hyperlink
    Hyperlink.Start Me
End Property

' A property has another value: a designer would save it.
Public Sub PropertyChanged(Optional ByVal PropertyName As Variant)
    Dim name As String, k As Long
    If mOuter = 0 Then Exit Sub
    If Not IsMissing(PropertyName) Then name = PropertyName
    If BindProc <> 0 And name <> "" Then k = ComCall(BindProc, -1, mSite, 3, StrPtr(name))
    Outside().HasChanged name
End Sub

' What it can give as a data source, and that something of that is another thing now.
Public Property Get DataMembers() As DataMembers
    Ready
    Set DataMembers = Gives.Members
End Property

Public Sub DataMemberChanged(ByVal DataMember As String)
    Gives.Again Me, DataMember
End Sub

Public Function CanPropertyChange(ByVal PropertyName As String) As Boolean
    CanPropertyChange = True
    If mOuter <> 0 Then CanPropertyChange = Outside().MayChange(PropertyName)
End Function
