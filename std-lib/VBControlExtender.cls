VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "VBControlExtender"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What a form sees of a UserControl (compiler/DESIGN.md "UserControls"): what every control has, and through the compiler and Late.bas all that
' the UserControl inside has itself. For each .ctl the compiler makes a class that extends this one.
Option Explicit
Inherits Control
Hides Click DblClick KeyDown KeyPress KeyUp MouseDown MouseMove MouseUp OLEStartDrag OLEDragOver OLEDragDrop OLEGiveFeedback OLESetData OLECompleteDrag
Hides MouseWheel MouseTilt MouseEnter MouseLeave MouseHover MouseCancel ContextMenu Help TouchDown TouchMove TouchUp TouchCancel Zoom Rotate
Hides CompositionBegin CompositionChange CompositionEnd WindowMessage
Hides BackColor ForeColor Enabled MousePointer MouseIcon Appearance RightToLeft Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru
Hides OLEDropMode OLEDrag OLEDragMode hWnd Refresh

' (Of the program's variables WithEvents: any event of the UserControl's own.)
Public Event ObjectEvent(Info As EventInfo)

Private mInside As UserControl    ' the UserControl itself: a new one each time the form is loaded (Compilation.InnerPlace, Runtime.ObjInside)
Private mKept As PropertyBag      ' its own properties in the .frm
Private mNew As Boolean           ' Controls.Add made it: InitProperties, not ReadProperties
Private mTold As Boolean          ' it has had Show
Private mDefault As Boolean
Private mCancel As Boolean
Private mThick As Boolean         ' Ambient.DisplayAsDefault
Private mAlign As Long
Private mRank As Long
Private mBinds As DataBindings
Private mBindField As String      ' DataField, DataSource and DataMember in the .frm
Private mBindSource As String
Private mBindMember As String
Private mBindFormat As StdDataFormat
Private mFileBinds As Collection  ' DataBindings of the .frm: DataBinding objects that hold what it says

' ---------------------------------------------------------------- data binding

' The bindable properties, "name|name", the default one first; a UserControl has them from its .ctl, one of another program from its library.
Friend Function BindNames() As String
    BindNames = mInside.BindNames
End Function

Friend Function AllBindings() As DataBindings
    If mBinds Is Nothing Then
        Set mBinds = New DataBindings
        mBinds.Start ObjPtr(Me), BindNames()
        If Not mFileBinds Is Nothing Then mBinds.FromFile mFileBinds
        If Not mBindFormat Is Nothing Then If mBinds.Count > 0 Then Set mBinds.Item(1).DataFormat = mBindFormat
    End If
    Set AllBindings = mBinds
End Function

Friend Function MakeBound() As DataBinding
    If AllBindings.Count = 0 Then RaiseNumber 438
    Set MakeBound = AllBindings.Item(1)
End Function

Friend Property Get Bound() As DataBinding
    If mBinds Is Nothing Then Exit Property
    If mBinds.Count > 0 Then Set Bound = mBinds.Item(1)
End Property

Friend Sub Unbind()
    If mBinds Is Nothing Then Exit Sub
    mBinds.Leave
    Set mBinds = Nothing
End Sub

Friend Sub BindAs(ByVal Other As Visual)
    Dim o As VBControlExtender
    Set o = Other
    If o.IsBound Then AllBindings.CopyOf o.AllBindings
End Sub

Friend Property Get IsBound() As Boolean
    IsBound = Not mBinds Is Nothing
End Property

Friend Sub PropertyAltered(ByVal Name As String)
    Dim b As DataBinding
    If mBinds Is Nothing Then Exit Sub
    Set b = mBinds.Named(Name)
    If Not b Is Nothing Then b.Altered
End Sub

Friend Function FormatHere() As StdDataFormat
    If mBindFormat Is Nothing Then Set mBindFormat = New StdDataFormat
    Set FormatHere = mBindFormat
End Function

' One of DataBindings in the .frm.
Friend Function FileBind(ByVal Name As String) As DataBinding
    Set FileBind = New DataBinding
    FileBind.Start 0, Name
    If mFileBinds Is Nothing Then Set mFileBinds = New Collection
    mFileBinds.Add FileBind
End Function

' (A name in the .frm: the properties are known once the control inside is there.)
Friend Sub JoinSource(ByVal On1 As Form)
    If mBindField <> "" Or mBindSource <> "" Then
        If AllBindings.Count > 0 Then MakeBound.DataMember = mBindMember: MakeBound.DataSourceName = mBindSource: MakeBound.DataField = mBindField
    End If
    If Not mFileBinds Is Nothing Then AllBindings.Join On1 Else If Not mBinds Is Nothing Then mBinds.Join On1
End Sub

Friend Function FeedFor(ByVal Member As String) As Feed
    Set FeedFor = FeedOf(Me, Member)
End Function

Friend Sub BindFirst(ByVal Name As String, ByVal Value As String)
    Select Case Name
    Case "DataField": mBindField = Value
    Case "DataSource": mBindSource = Value
    Case "DataMember": mBindMember = Value
    End Select
End Sub

Public Property Get DataBindings() As DataBindings
    Ready
    Set DataBindings = AllBindings()
End Property

' ---------------------------------------------------------------- for std-lib: its life

' A new UserControl of the class of the .ctl: the compiler writes that.
Friend Function [@inner]() As UserControl
End Function

Friend Sub Reset()
    ResetExtender
End Sub

Friend Sub ResetExtender()
    ResetShared vbButtonText, vbButtonFace
    Set mInside = Nothing
    Set mKept = New PropertyBag
    mBindField = "": mBindSource = "": mBindMember = "": Set mBindFormat = Nothing: Set mFileBinds = Nothing
    mNew = False: mTold = False: mDefault = False: mCancel = False: mThick = False: mAlign = 0: mRank = 0
    MakeInside = AddressOf Components.InsideNeeded
    ControlProc = AddressOf Components.ControlMessage
End Sub

' A property of its own in the .frm.
Friend Sub Keep(ByVal Name As String, ByVal Value As Variant)
    mKept.Keep Name, Value
End Sub

Friend Function KeepFont(ByVal Name As String) As StdFont
    Set KeepFont = New StdFont
    mKept.Keep Name, KeepFont
End Function

Friend Property Get Kept() As PropertyBag
    Set Kept = mKept
End Property

' (An element that Load makes reads what the .frm says of the first one.)
Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As VBControlExtender
    CopyControl Other
    Set o = Other
    Set mKept = o.Kept
    mAlign = o.DockedAt: mRank = o.DockRank
End Sub

Friend Sub StartSize()
    StartAs 0, 0
    mNew = True
End Sub

Friend Sub Build()
    Dim c As UserControl, r(0 To 3) As Long
    Set c = [@inner]
    c.Start ObjPtr(Me), VisualAt(BoxAddress).Handle
    Set mInside = c
    c.Join
    Handle = c.Handle
    ' (without a size in the .frm it has that of the .ctl)
    If TwipsWidth = 0 And TwipsHeight = 0 Then
        Win32.GetWindowRect Handle, VarPtr(r(0))
        PutSize TwipsLeft, TwipsTop, ToTwips(r(2) - r(0)), ToTwips(r(3) - r(1))
    End If
    If [@Handled]("@CARRY", "") Then If Bares > 0 Then If Not BareFormOf(Me) Is Nothing Then If c.MayBeBare Then c.GoBare True Else FormError 724
    PlaceChanged
    c.ReadArea
    If c.InvisibleAtRuntime Then FormObject(FormAddress).LessTabs
    If FormObject(FormAddress).IsCarrier Then Exit Sub             ' (the container says when it goes on: Settle)
    Settle
End Sub

' It gets its properties, its first Resize, and is seen.
Friend Sub Settle()
    SettleInside
End Sub

Friend Sub SettleInside()
    Dim c As UserControl
    Set c = mInside
    If mNew Then c.RaiseInit Else c.RaiseRead mKept
    If Handle = 0 Then Exit Sub
    c.OpenData
    If Handle = 0 Then Exit Sub
    c.SizeFirst
    If Handle = 0 Or Not OwnShown Or IsUnseen(c) Then Exit Sub
    Win32.ShowWindow Handle, 8
    If FormObject(FormAddress).WasShown Then Appear
End Sub

Friend Property Get NeedsWindow() As Boolean
    If Not mInside Is Nothing Then NeedsWindow = Not mInside.MayBeBare
End Property

Friend Sub GoBare(ByVal Wanted As Boolean)
    If Not mInside Is Nothing Then mInside.GoBare Wanted
End Sub

' InvisibleAtRuntime. (In the IDE's designer it is seen.)
Private Function IsUnseen(ByVal C As UserControl) As Boolean
    If C.InvisibleAtRuntime Then IsUnseen = FormObject(FormAddress).Told(-709, True)
End Function

' Opens the control's property pages in a dialog: a tab for each, OK, Cancel, Apply. Error 438: it has none.
Public Sub ShowPropertyPages()
    Ready
    PagesOver TopWindowOf(Handle)
End Sub

' The same over the window Owner (0: Pages.PagesPlace says where).
Friend Sub PagesOver(ByVal Owner As LongLong)
    Dim o As PageOpener
    ObjFromProgram "%", VarPtr(o)
    If o Is Nothing Then RaiseNumber 438
    If Not o.OpenPages(mInside, Owner) Then RaiseNumber 438
End Sub

' What it writes of itself into the form's file, for the IDE (Lives.bas).
Friend Sub WriteInto(ByVal Bag As LiveBag)
    mInside.RaiseWrite Bag
End Sub

' ---- it is an ActiveX control: the UserControl is what the container holds, and has the form that this one is on (Carrier.cls)

Friend Function Loosen() As UserControl
    Set Loosen = mInside
    ObjRelease MemLongLong(VarPtr(mInside))        ' (from now on it is known here, but not held)
End Function

Friend Sub TakeBag(ByVal Bag As PropertyBag)
    mNew = (Bag Is Nothing)
    If Not mNew Then Set mKept = Bag
End Sub

' It is not seen any more, but may be again.
Friend Sub Disappear()
    If mTold Then mTold = False: mInside.RaiseHide
End Sub

' The UserControl ends.
Friend Sub InsideGone()
    mTold = False
    mInside.Part
    DropWindow
    MemLongLong(VarPtr(mInside)) = 0
End Sub

' Its form's window is about to go: what stands on it ends, then the UserControl does, unless the program has it somewhere.
Friend Sub Closing()
    If Not mInside Is Nothing Then CloseContents Me
    CloseInside
End Sub

Friend Sub CloseInside()
    Dim c As UserControl, h As LongLong
    If mInside Is Nothing Then DropWindow: Exit Sub
    Set c = mInside
    If ProjectCarried Then
        h = c.Handle
        If h = 0 Then h = FormObject(FormAddress).Handle
    End If
    If mTold Then mTold = False: c.RaiseHide
    c.Part
    DropWindow
    If ProjectCarried Then SysLockEnter InsideGate       ' (another thread may be about to count it: Runtime.ObjInsideCounted)
    Set mInside = Nothing
    If ProjectCarried Then
        SysLockLeave InsideGate
        KeepLeaving c, h
    End If
End Sub

Friend Sub Vanish()
    Dim h As LongLong
    h = Handle
    If OwnShown Then OwnShown = False: ShownChanged
    Closing
    If h <> 0 Then If Win32.IsWindow(h) <> 0 Then Win32.DestroyWindow h
    If ProjectCarried Then LeavingGone
    VisualAt(BoxAddress).BoxGone ObjPtr(Me)
    IsGone = True
End Sub

Friend Function HitAt(ByVal X As Long, ByVal Y As Long) As Long
    HitAt = mInside.HitAt(X, Y)
End Function

Friend Sub RaiseObject(ByVal Info As EventInfo)
    RaiseEvent ObjectEvent(Info)
End Sub

' ---------------------------------------------------------------- it is shown and hidden: Show comes when the form's window is there

Friend Sub Appear()
    If mTold Or mInside Is Nothing Or Not OwnShown Then Exit Sub
    If IsUnseen(mInside) Then Exit Sub
    mInside.TellControls
    Win32.PostMessageW Handle, 32770, 0, 0         ' WM_APP + 2
End Sub

Friend Sub Appeared()
    If mTold Or mInside Is Nothing Or Not OwnShown Then Exit Sub
    mTold = True
    mInside.RaiseShow
End Sub

Friend Property Get TakesTab() As Boolean
    TakesTab = True
    If Not mInside Is Nothing Then TakesTab = Not mInside.InvisibleAtRuntime
End Property

Friend Sub ShownChanged()
    If mInside Is Nothing Then Exit Sub
    If mInside.InvisibleAtRuntime Then Exit Sub
    PutShown
    If OwnShown Then
        If FormObject(FormAddress).WasShown Then Appear
    ElseIf mTold Then
        mTold = False
        mInside.RaiseHide
    End If
End Sub

' ---------------------------------------------------------------- what the UserControl decides

Friend Property Get IsOn() As Boolean
    IsOn = True
    If Not mInside Is Nothing Then IsOn = mInside.IsOn
End Property

Friend Property Get SeesThrough() As Boolean
    If Not mInside Is Nothing Then SeesThrough = mInside.SeesThrough
End Property

Friend Sub Spoil(ByVal R As LongLong, ByVal Back As Boolean, Optional ByVal Kids As Boolean)
    If Not mInside Is Nothing Then mInside.Spoil R, Back, Kids
End Sub

Friend Property Get IsContainer() As Boolean
    IsContainer = mInside.ControlContainer
End Property

Friend Property Get Units() As Scales
    Set Units = mInside.Units
End Property

Friend Sub BoxGone(ByVal Address As LongLong)
    mInside.BoxGone Address
End Sub

Friend Function BoxUnder(ByVal X As Long, ByVal Y As Long) As Control
    Set BoxUnder = mInside.BoxUnder(X, Y)
End Function

Friend Function MouseX(ByVal Pixels As Long) As Single
    MouseX = mInside.MouseX(Pixels)
End Function

Friend Function MouseY(ByVal Pixels As Long) As Single
    MouseY = mInside.MouseY(Pixels)
End Function

Friend Function CanFocus() As Boolean
    If mInside Is Nothing Then Exit Function
    If mInside.CanGetFocus And Not mInside.InvisibleAtRuntime Then CanFocus = IsOpen()
End Function

Friend Function HasFocus() As Boolean
    Dim h As LongLong
    If Handle = 0 Then Exit Function
    If FormObject(FormAddress).FocusedAt <> ObjPtr(Me) Then Exit Function        ' (another control may stand on it)
    h = FocusNow()
    If h = Handle Then HasFocus = True Else HasFocus = Win32.IsChild(Handle, h) <> 0
End Function

Friend Sub Enter(ByVal Back As Boolean)
    Dim c As Control
    If Back Then Set c = mInside.LastStop() Else Set c = mInside.FirstStop()
    If c Is Nothing Then GiveFocus Handle Else c.Enter Back
End Sub

Friend Sub RaiseEnter()
    If Not mInside Is Nothing Then mInside.RaiseEnter
End Sub

Friend Sub RaiseExit()
    If Not mInside Is Nothing Then mInside.RaiseExit
End Sub

Friend Sub Leaves()
    If Not mInside Is Nothing Then mInside.Forget
End Sub

Friend Function RaiseValidate() As Boolean
    If mInside.AskInside() Then RaiseValidate = AskValidate()
End Function

Friend Sub Gather(List() As LongLong, ByRef Count As Long)
    If mInside Is Nothing Then Exit Sub
    If OwnShown And IsOn Then mInside.Gather List, Count
End Sub

Friend Function DeepFocus() As LongLong
    If Not mInside Is Nothing Then DeepFocus = mInside.DeepFocus()
    If DeepFocus = 0 Then DeepFocus = ObjPtr(Me)
End Function

Friend Function HasLetter(ByVal Letter As Long) As Boolean
    If Not mInside Is Nothing Then HasLetter = InStr(UCase$(mInside.AccessKeys), ChrW$(Letter)) > 0
End Function

Friend Sub AccessPressed(ByVal Alone As Boolean)
    Dim done As Boolean, c As UserControl
    Set c = mInside
    If c.ForwardFocus Then
        done = FormOf().FocusNext(Me, False)
    ElseIf CanFocus() Then
        If Not HasFocus() Then Enter False
    End If
    c.RaiseAccess AscW(LCase$(ChrW$(AccessNow)))
End Sub

' DefaultCancel: Enter and Esc press it.
Friend Property Get TakesEnter() As Boolean
    If mInside Is Nothing Then Exit Property
    TakesEnter = mInside.DefaultCancel
    If Not TakesEnter Then TakesEnter = mInside.InsideTakesEnter
End Property

Friend Sub Press()
    If mInside.DefaultCancel Then mInside.RaiseAccess 13
End Sub

Friend Sub PressCancel()
    If mInside.DefaultCancel Then mInside.RaiseAccess 27
End Sub

Friend Property Get IsDefault() As Boolean
    IsDefault = mDefault
End Property

Friend Property Get IsCancel() As Boolean
    IsCancel = mCancel
End Property

Friend Sub NoDefault()
    mDefault = False
End Sub

Friend Sub NoCancel()
    mCancel = False
End Sub

Friend Sub ShowDefault(ByVal Thick As Boolean)
    If Thick = mThick Then Exit Sub
    If Not ActsAsButton Then Exit Sub
    mThick = Thick
    If Not FormObject(FormAddress).IsCarrier Then TellAmbient "DisplayAsDefault"          ' (else its container says that)
End Sub

Friend Sub TellAmbient(ByVal Name As String)
    mInside.RaiseAmbient Name
End Sub

' DefaultCancel and Alignable.
Friend Property Get ActsAsButton() As Boolean
    If Not mInside Is Nothing Then ActsAsButton = mInside.DefaultCancel
End Property

Friend Property Get MayAlign() As Boolean
    If Not mInside Is Nothing Then MayAlign = mInside.Alignable
End Property

Friend Property Get IsThick() As Boolean
    IsThick = mThick
End Property

Friend Sub AmbientChanged(ByVal Name As String)
    If mInside Is Nothing Then Exit Sub
    If FormObject(FormAddress).TellsAmbient Then mInside.RaiseAmbient Name
End Sub

Friend Property Get MayStandFree() As Boolean
    MayStandFree = True
End Property

Friend Property Get DockedAt() As Long
    DockedAt = mAlign
End Property

Friend Property Get DockRank() As Long
    DockRank = mRank
End Property

' ---------------------------------------------------------------- the members

' The UserControl itself, without what the form adds.
Public Property Get Object() As Object
    Ready
    Set Object = mInside
End Property

' (Only a UserControl with DefaultCancel has these two, only one with Alignable the third.)
Public Property Get Default() As Boolean
    Ready
    If Not ActsAsButton Then RaiseNumber 438
    Default = mDefault
End Property

Public Property Let Default(ByVal NewDefault As Boolean)
    Dim old As Control
    Ready
    If Not IsRaw Then If Not ActsAsButton Then RaiseNumber 438
    If NewDefault = mDefault Then Exit Property
    If NewDefault Then
        Set old = FormOf().DefaultButton
        If Not old Is Nothing Then old.NoDefault
    End If
    mDefault = NewDefault
    If Not FormOf().IsMaking Then FormOf().ShowDefaults
End Property

Public Property Get Cancel() As Boolean
    Ready
    If Not ActsAsButton Then RaiseNumber 438
    Cancel = mCancel
End Property

Public Property Let Cancel(ByVal NewCancel As Boolean)
    Dim old As Control
    Ready
    If Not IsRaw Then If Not ActsAsButton Then RaiseNumber 438
    If NewCancel = mCancel Then Exit Property
    If NewCancel Then
        Set old = FormOf().CancelButton
        If Not old Is Nothing Then old.NoCancel
    End If
    mCancel = NewCancel
End Property

Public Property Get Align() As Integer
    Ready
    If Not MayAlign Then RaiseNumber 438
    Align = mAlign
End Property

Public Property Let Align(ByVal NewAlign As Integer)
    Ready
    If Not IsRaw Then If Not MayAlign Then RaiseNumber 438
    If NewAlign < 0 Or NewAlign > 4 Then RaiseNumber 380
    If NewAlign = 0 And BoxAddress = FormAddress Then If FormObject(FormAddress).AlignsAll Then Exit Property
    If NewAlign <> mAlign And NewAlign <> 0 Then mRank = FormObject(FormAddress).NextDock()
    mAlign = NewAlign
    If Not IsRaw Then FormOf().DockAll
End Property

Friend Property Let Negotiate(ByVal NewValue As Boolean)
End Property
