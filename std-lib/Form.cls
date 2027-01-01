VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "ControlBox HasDC MaxButton MDIChild MinButton Moveable NegotiateMenus ShowInTaskbar StartUpPosition WhatsThisButton WhatsThisHelp"
Attribute VB_Ext_KEY = "Carried members", "ArrayList Block ShowHere ShowFor WindowOfTop"
Attribute VB_Ext_KEY = "Unread", "ClientHeight ClientLeft ClientTop ClientWidth"
' VB6's Form (vb6-lang/20-forms.md). A form module extends it: the compiler writes @props and @make from the header of the .frm.
Option Explicit
Inherits Visual
Hides DataSource DataField DataMember DataChanged DataFormat
Hides LinkItem LinkTimeout LinkExecute LinkPoke LinkRequest LinkSend

Public Event Load()
Public Event Unload(Cancel As Integer)
Public Event QueryUnload(Cancel As Integer, UnloadMode As Integer)
Public Event Resize()
Public Event Activate()
Public Event Deactivate()
Public Event Paint()
Public Event LinkOpen(Cancel As Integer)
Public Event LinkClose()
Public Event LinkError(LinkErr As Integer)
Public Event LinkExecute(CmdStr As String, Cancel As Integer)
' (VB6 has none of these.) It stands at another place; the user begins and ends to move or size it with the mouse or the arrow keys; meanwhile the
' place and size it is about to get, in twips, which the program may change; its menus are used and left.
Public Event Move()
Public Event SizeMoveBegin()
Public Event SizeMoveEnd()
Public Event Sizing(X As Single, Y As Single, Width As Single, Height As Single)
Public Event MenuOpen()
Public Event MenuClose()
Public Event AppCommand(ByVal Cmd As Integer, Handled As Boolean)
Public Event DataReceived(ByVal ID As LongPtr, Data() As Byte)
Public Event DpiChanged(ByVal Dpi As Integer)

Private mState As Long            ' 0 not loaded, 1 being made, 2 loaded, 3 being unloaded
Private mDocking As Boolean
Private mDocks As Long            ' how often a control was aligned
Private mBusy As Long             ' above 0 in Resize and Paint: error 365 for Unload
Private mList As Collection       ' the controls, in the order of the .frm; they stay as long as the form object
Private mArrays As Collection     ' the control arrays
Private mMade As Long             ' how many controls with a TabIndex this load has made
Private mTitle As String
Private mFirstX As Long           ' ClientLeft, ClientTop, ClientWidth, ClientHeight
Private mFirstY As Long
Private mFirstW As Long
Private mFirstH As Long
Private mBorder As Long
Private mStyleNow As Long         ' the BorderStyle that the window has
Private mBox As Boolean           ' ControlBox
Private mMin As Boolean
Private mMax As Boolean
Private mCanMove As Boolean
Private mBar As Boolean           ' ShowInTaskbar
Private mStart As Long            ' StartUpPosition
Private mPlaced As Boolean        ' the program placed it, or it was shown
Private mWinState As Long
Private mPreview As Boolean
Private mClip As Boolean
Private mSpares As Boolean        ' drawing leaves out the controls with a window: ClipControls as it was when the form was loaded
Private mPalette As Long           ' PaletteMode Xor FirstPalette
Private mColors As StdPicture     ' Palette
Private mTopic As String
Private mLink As Long
Private mAskButton As Boolean     ' WhatsThisButton
Private mAskHelp As Boolean
Private mShown As Boolean
Private mTold As Boolean          ' it has been shown since it was loaded
Private mShowFirst As Boolean     ' Visible in the .frm
Private mHold As Boolean          ' WM_SIZE is looked at afterwards
Private mSeen As Boolean          ' Resize for the first showing is done
Private mSeenW As Long            ' the client area and the state at the last Resize
Private mSeenH As Long
Private mSeenState As Long
Private mSeenX As Long            ' the place at the last Move, in pixels
Private mSeenY As Long
Private mOwner As LongLong        ' the form that owns it
Private mModal As Boolean
Private mModalWas As LongLong
Private mOthers As LongLong       ' Runtime.OthersAtModal's
#If GtkControls Then
Private mGtkHolds As Long         ' how many modal forms of GTK's this one waits for
#End If
Private mBackTo As LongLong       ' the window that was active before it was shown modally
Private mFocused As LongLong      ' the control that has the focus, or gets it with the form
Private mBoard As Board           ' the controls without a window, the mouse, painting
Private mOwnMenus As Boolean      ' NegotiateMenus False
Private mMenus As MenuBar         ' Nothing for a form without menus
Private mTitled As Boolean        ' BorderStyle 0, but it has a menu bar: that needs a title
Private mIcon As StdPicture
Private mIconBig As LongLong      ' what Windows shows of it: to be given back
Private mIconSmall As LongLong

Private Sub Class_Initialize()
    If ProjectCarried Then RootBegins ObjPtr(Me)
    Set mList = New Collection
    Set mArrays = New Collection
End Sub

Private Sub Class_Terminate()
    Dim c As Control, a As ControlArray
    If ProjectCarried Then RootEnds ObjPtr(Me)
    For Each c In mList
        c.Orphan
    Next
    For Each a In mArrays
        a.Orphan
    Next
    DropIcons
End Sub

' ---------------------------------------------------------------- loading

' Where Print would write, and its font.
Friend Function PenPlace(P() As Long) As LongLong
    Surface.PenPixels P
    PenPlace = OwnFont.Handle()
End Function

' The properties of the form in the .frm, and the controls: a form module has its own.
Friend Sub [@props]()
End Sub

Friend Sub [@make]()
End Sub

' A new element of the control array Name.
Friend Function [@new](ByVal Name As String) As Control
End Function

' ---------------------------------------------------------------- what an MDI form and its children do their own way (MDIForm.cls, ChildForm.cls)

' Before it is loaded.
Friend Sub BeforeLoad()
End Sub

' More defaults of a form that is loaded now.
Friend Sub ResetMore()
End Sub

' It shows itself after Load.
Friend Property Get ShowsItself() As Boolean
End Property

' Its window has the bar of its menus itself.
Friend Property Get HasOwnBar() As Boolean
    HasOwnBar = True
End Property

Friend Sub PutBar(ByVal Bar As LongLong)
    If Win32.GetMenu(Handle) <> Bar Then Win32.SetMenu Handle, Bar Else If Bar <> 0 Then Win32.DrawMenuBar Handle
End Sub

' The items of its bar are about to change: nothing of Windows' own may stand among them.
Friend Sub FreeBar()
End Sub

Friend Function ParentNow() As LongLong
    ParentNow = MainWindow
End Function

' Where it comes up and how large, in pixels (&H80000000: Windows decides).
Friend Sub FirstPlace(ByRef X As Long, ByRef W As Long, ByRef H As Long)
End Sub

Friend Sub WindowMade()
End Sub

Friend Sub ShowWindowAs(ByVal How As Long)
    Win32.ShowWindow Handle, How
#If GtkControls Then
    If How <> 2 Then GtkSys.ComesFront Handle
#End If
End Sub

Friend Sub HideWindow()
    Win32.ShowWindow Handle, 0
End Sub

' It is shown already, and Show is called.
Friend Sub ComeForward()
    Win32.ShowWindow Handle, 5
    If Win32.GetActiveWindow() <> Handle Then Win32.SetFocus Handle
#If GtkControls Then
    GtkSys.ComesFront Handle
#End If
End Sub

' Its window goes (Handle is 0 already).
Friend Sub CloseWindow(ByVal Window As LongLong)
    If Not mMenus Is Nothing Then Win32.SetMenu Window, 0
    Win32.DestroyWindow Window
End Sub

' The place on the screen, in pixels, that Left and Top count from.
Friend Sub Origin(P() As Long)
End Sub

' The error of Show with vbModal.
Friend Sub CheckModal()
End Sub

' The aligned controls have their places before Resize; this is what they leave, in twips.
Friend Property Get DocksFirst() As Boolean
End Property

Friend Sub RestArea(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
End Sub

' Every control on it keeps to an edge; Box may stand on it.
Friend Property Get AlignsAll() As Boolean
End Property

Friend Function Takes(ByVal Box As Control) As Boolean
    Takes = True
End Function

' The form whose window is active when it is: of a child the MDI form.
Friend Function TopForm() As Form
    Set TopForm = Me
End Function

' The focus came to it or to something on it.
Friend Sub FocusHere()
End Sub

Friend Sub ForgetControl()
    mFocused = 0
End Sub

Friend Property Get FocusedAt() As LongLong
    FocusedAt = mFocused
End Property

' A key with Ctrl that MDI forms know (Place: its MSG).
Friend Function FrameKey(ByVal Place As LongLong) As Boolean
End Function

' ---------------------------------------------------------------- what a UserControl does its own way: it is a form that stands on another
' one (compiler/DESIGN.md "UserControls")

' What its form, or the UserControl that it stands on, sees of it; Nothing for a form.
Friend Function Host() As Control
End Function

' The form that all of it is on.
Friend Function RealForm() As Form
    Set RealForm = Me
End Function

' It is loaded now.
Friend Sub Enlist()
    Loaded.Put Me
    If ProjectCarried Then CountForm Me, True
End Sub

' It is made: Load.
Friend Sub Begins()
    If LinkProc <> 0 Then LinkTells 4, 0
    RaiseEvent Load
    OpenData
    If mState = 2 Then If mShowFirst Or ShowsItself Then ShowNow
End Sub

' The Data controls on it open their databases.
Friend Sub OpenData()
    Dim k As Long
    If DataProc <> 0 And mState = 2 Then k = ComCall(DataProc, -1, ObjPtr(Me), 1, 0)
End Sub

Friend Property Get HostIsOpen() As Boolean
    HostIsOpen = True
End Property

' ---- what the form that carries an ActiveX control does its own way (Carrier.cls)

Friend Property Get IsCarrier() As Boolean
End Property

' The ambient property with the number Id: Otherwise, unless a container says something else.
Friend Function Told(ByVal Id As Long, ByVal Otherwise As Variant) As Variant
    If IsObject(Otherwise) Then Set Told = Otherwise Else Told = Otherwise
End Function

' The controls on it hear of other ambient properties; events are held back.
Friend Property Get TellsAmbient() As Boolean
    TellsAmbient = True
End Property

Friend Property Get IsFrozen() As Boolean
End Property

' The control has no window in its container, which does this for it (FormData.BareAsks).
Friend Property Get IsBare() As Boolean
End Property

Friend Sub Bare(ByVal What As BareAsks, ByVal H As LongLong, ByVal P As LongLong)
End Sub

' ... or it has one with the shape of what is drawn: the window H is drawn into that; it is to be found again (Now1: at once, if it has to be);
' its picture as a context (Dc 0), or whether Dc is that.
Friend Function ShapeHas(ByVal H As LongLong) As Boolean
End Function

Friend Sub Reshape(ByVal Now1 As Boolean)
End Sub

Friend Function ShapeDc(ByVal Dc As LongLong) As LongLong
End Function

' All that is on it without a window of its own is painted into Dc.
Friend Sub PaintBare(ByVal Dc As LongLong)
    mBoard.PaintInto Dc
End Sub

' The control wants to be so large, in twips; a property of it is about to change, or has; it has other access keys.
Friend Sub InsideSized(ByVal Wide As Long, ByVal High As Long)
End Sub

Friend Function MayChange(ByVal Name As String) As Boolean
    MayChange = True
End Function

Friend Sub HasChanged(ByVal Name As String)
End Sub

Friend Sub KeysChanged()
End Sub

' What the container adds to the control, and the container; Nothing when it has none.
Friend Function FarExtender() As Object
End Function

Friend Function FarParent() As Object
End Function

' Goes to another document (How 0: Target), back (-1) or forward (1). False: it is no window that does that (DocumentFrame.frm).
Friend Function Travel(ByVal How As Long, ByVal Target As String) As Boolean
End Function

' The button that Enter presses when none has the focus.
Friend Function EnterButton() As Control
    Set EnterButton = DefaultButton()
End Function

' It has been shown.
Friend Property Get WasShown() As Boolean
    WasShown = mTold
End Property

Friend Sub TellControls()
    Dim c As Control
    mTold = True
    If ControlProc = 0 And DataProc = 0 Then Exit Sub               ' (there is no UserControl and no Data control)
    For Each c In mList
        c.Appear
    Next
End Sub

' Its size changes silently until SizeFirst, which raises the first Resize.
Friend Sub HoldSize()
    mHold = True
End Sub

Friend Sub SizeFirst()
    mHold = False
    ReadArea
    mBusy = mBusy + 1
    RaiseEvent Resize
    mBusy = mBusy - 1
    DockAll
End Sub

Friend Sub LoadInside()
    LoadNow
End Sub

' What it is on also stands on this one: its controls without a window are drawn with its own.
Friend Property Let Carries(ByVal Address As LongLong)
    mBoard.Other = Address
End Property

' QueryUnload's UnloadMode when the form that it belongs to is unloaded.
Friend Property Get AskMode() As Integer
    AskMode = vbFormOwner
End Property

' The next showing raises Resize again.
Friend Sub Unsee()
    mSeen = False
End Sub

Friend Sub Ready()
    If mState <> 0 Then Exit Sub
    LoadNow
End Sub

Friend Property Get IsMaking() As Boolean
    IsMaking = (mState = 1)
End Property

Friend Property Get IsLoaded() As Boolean
    IsLoaded = (mState <> 0)
End Property

Private Sub LoadNow()
    Dim n As Long, what As String, from As String
    GuiStart
    If ProjectCarried Then MemLongLong(ObjPtr(Me) + OBJ_HOME) = HomeNumber          ' (a UserControl, with its form)
    BeforeLoad
    If mState <> 0 Then Exit Sub                   ' (what it needs has loaded it meanwhile)
    mState = 1
    Reset
    On Error GoTo failed
    [@props]
    MakeWindow
    Enlist
    [@make]
    If Not mMenus Is Nothing Then StartMenus
    DockAll
    RenumberTabs 0, -1
    ShowDefaults
    On Error GoTo 0
    mState = 2
    Begins
    Exit Sub
failed:
    n = Err.Number: what = Err.Description: from = Err.Source
    TearDown
    Err.Raise n, from, what
End Sub

Private Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    mMade = 0: mTitle = "": mBorder = 2: mBox = True: mMin = True: mMax = True: mCanMove = True: mBar = True
    mFirstX = 0: mFirstY = 0: mFirstW = 4800: mFirstH = 3600
    mStart = 0: mPlaced = False: mWinState = 0: mPreview = False: mClip = True: mSpares = True: mPalette = 0
    mTopic = OwnName: mLink = 0: mAskButton = False: mAskHelp = False
    mShown = False: mTold = False: mShowFirst = False: mHold = False: mSeen = False: mBusy = 0
    mOwner = 0: mModal = False: mFocused = 0
#If GtkControls Then
    mGtkHolds = 0
#End If
    Set mBoard = New Board
    mBoard.Start ObjPtr(Me)
    Set mIcon = Nothing
    Set mColors = Nothing
    Set mMenus = Nothing
    mTitled = False
    ResetMore
End Sub

' The window's styles (WS_CLIPSIBLINGS always).
Friend Function Styles() As Long
    Styles = FormStyles()
End Function

Friend Function FormStyles() As Long
    Dim s As Long
    s = &H4000000
    If mBorder <> 0 Or mTitled Then
        s = s Or &H800000                                         ' WS_BORDER
        If mBox Or mTitle <> "" Then s = s Or &H400000            ' WS_CAPTION, with the border
        If mBorder = 2 Or mBorder = 5 Then s = s Or &H40000       ' WS_THICKFRAME
        If mBox Then s = s Or &H80000                             ' WS_SYSMENU
    End If
    If mBorder = 3 Then
        s = s Or 128                                              ' DS_MODALFRAME: a dialog has no such boxes
    ElseIf s <> &H4000000 Then
        If mMin Then s = s Or &H20000
        If mMax Then s = s Or &H10000                             ' (Windows does not show them on a tool window)
    End If
    If mSpares Then s = s Or &H2000000                            ' WS_CLIPCHILDREN
    FormStyles = s
End Function

Friend Function ExStyles() As Long
    ExStyles = FormExStyles()
End Function

Friend Function FormExStyles() As Long
    Dim s As Long
    If mBar Then s = &H40000                                      ' WS_EX_APPWINDOW
    If mBorder >= 2 Then s = s Or 256                             ' WS_EX_WINDOWEDGE
    If mBorder = 3 Then s = s Or 1                                ' WS_EX_DLGMODALFRAME
    If mBorder >= 4 Then s = s Or 128                             ' WS_EX_TOOLWINDOW
    If mAskButton And Not mMin And Not mMax Then s = s Or 1024    ' WS_EX_CONTEXTHELP
    If OwnRight Then s = s Or &H3000                              ' WS_EX_RIGHT, WS_EX_RTLREADING
    FormExStyles = s
End Function

Friend Sub SideTurned()
    If Handle = 0 Then Exit Sub
    Win32.SetWindowLongPtrW Handle, -20, ExStyles()
    If Not mMenus Is Nothing Then mMenus.Fill
    Win32.SetWindowPos Handle, 0, 0, 0, 0, 0, 55                   ' SWP_FRAMECHANGED and nothing else
End Sub

Private Sub MakeWindow()
    Dim r(0 To 3) As Long, s As Long, ex As Long, h As LongLong, x As Long, y As Long, w As Long, high As Long, kind As String
    kind = FORM_CLASS
    If Not Surface.HasDC Then kind = PLAIN_CLASS
    mStyleNow = mBorder
    s = Styles(): ex = ExStyles()
    r(0) = ToPixels(mFirstX): r(1) = ToPixels(mFirstY)
    r(2) = r(0) + ToPixels(mFirstW): r(3) = r(1) + ToPixels(mFirstH)
    Win32.AdjustWindowRectEx VarPtr(r(0)), s, 0, ex
    x = r(0): y = r(1): w = r(2) - r(0): high = r(3) - r(1)
    If mStart = 3 Then x = &H80000000: y = 0                      ' CW_USEDEFAULT
    FirstPlace x, w, high
    h = Win32.CreateWindowExW(ex, StrPtr(kind), StrPtr(mTitle & ""), s, x, y, w, high, ParentNow(), 0, SysInstance(), 0)
    If h = 0 Then RaiseNumber 7
    Handle = h
    ' (Windows gives a window without a parent a title of its own accord)
    If (s And &H40000000) = 0 And (Win32.GetWindowLongPtrW(h, -16) And &HFFFFFFFF^) <> s Then
        Win32.SetWindowLongPtrW h, -16, s
        Win32.SetWindowPos h, 0, x, y, w, high, IIf(mStart = 3, 54, 52)      ' SWP_FRAMECHANGED, SWP_NOACTIVATE, SWP_NOZORDER (SWP_NOMOVE)
    End If
    MarkWindow h, ObjPtr(Me)
    If Not IsOn Then Win32.EnableWindow h, 0
    ShowIcon
    WindowMade
    ReadArea
End Sub

' The menus of the .frm are known. The client area keeps the size that the .frm gives it: the bar comes on top.
Private Sub StartMenus()
    Dim r(0 To 3) As Long, i As Long, more As Long, x As Long
    mMenus.Fill
    If Not HasOwnBar Then mMenus.ShowBar: ReadArea: Exit Sub
    If Not mMenus.IsSeen Then Exit Sub
    If mBorder = 0 Then
        mTitled = True
        Win32.SetWindowLongPtrW Handle, -16, Styles()
        Win32.SetWindowLongPtrW Handle, -20, ExStyles()
    End If
    mMenus.ShowBar
    r(0) = ToPixels(mFirstX): r(1) = ToPixels(mFirstY)
    r(2) = r(0) + ToPixels(mFirstW): r(3) = r(1) + ToPixels(mFirstH)
    Win32.AdjustWindowRectEx VarPtr(r(0)), Styles(), 1, ExStyles()
    Win32.SetWindowPos Handle, 0, r(0), r(1), r(2) - r(0), r(3) - r(1), IIf(mStart = 3, 54, 52)
    ' (a bar of several lines)
    For i = 1 To 3
        ReadArea
        more = ToPixels(mFirstH) - mSeenH
        If more <= 0 Then Exit For
        Win32.SetWindowPos Handle, 0, 0, 0, PlaceNow(2), PlaceNow(3) + more, 22
    Next
End Sub

' The client area as it is now, in pixels, and the scale's idea of it.
Friend Sub ReadArea()
    Dim r(0 To 3) As Long
    Win32.GetClientRect Handle, VarPtr(r(0))
    mSeenW = r(2): mSeenH = r(3)
    Units.SetArea ToTwips(r(2)), ToTwips(r(3))
End Sub

' ---------------------------------------------------------------- unloading

' QueryUnload, for the forms it owns too: False when one of them says no.
Friend Function AskUnload(ByVal Mode As Integer) As Boolean
    Dim no As Integer, f As Form
    If mState <> 2 Then AskUnload = True: Exit Function
    If DataProc <> 0 Then If ComCall(DataProc, -1, ObjPtr(Me), 2, 0) <> 0 Then Exit Function
    mState = 3
    RaiseEvent QueryUnload(no, Mode)
    If no = 0 Then
        AskUnload = True
        If ProjectCarried Then
            ' (one that it owns may be another thread's)
            For Each f In AllForms()
                If f.OwnerAt = ObjPtr(Me) Then
                    If Not f.AskUnload(f.AskMode) Then AskUnload = False: Exit For
                End If
            Next
        Else
            For Each f In Loaded
                If f.OwnerAt = ObjPtr(Me) Then
                    If Not f.AskUnload(f.AskMode) Then AskUnload = False: Exit For
                End If
            Next
        End If
    End If
    mState = 2
End Function

' Unload, for the forms it owns first: False when one of them says no.
Friend Function UnloadAsked() As Boolean
    Dim no As Integer, f As Form
    If mState <> 2 Then UnloadAsked = True: Exit Function
    mState = 3
    If ProjectCarried Then
        For Each f In AllForms()
            If f.OwnerAt = ObjPtr(Me) Then
                If Not f.UnloadAsked() Then mState = 2: Exit Function
            End If
        Next
    Else
        For Each f In Loaded
            If f.OwnerAt = ObjPtr(Me) Then
                If Not f.UnloadAsked() Then mState = 2: Exit Function
            End If
        Next
    End If
    If ProjectCarried Then CarryLeaves 1
    RaiseEvent Unload(no)
    If ProjectCarried Then CarryLeaves -1
    If no <> 0 Then mState = 2: Exit Function
    TearDown
    UnloadAsked = True
End Function

' The Unload statement and the close button. (Inside its own QueryUnload and Unload nothing happens, as in VB6.)
Friend Sub UnloadNow(ByVal Mode As Integer)
    Dim done As Boolean
    If mState = 0 Or mState = 3 Then Exit Sub
    If mState = 1 Or mBusy > 0 Then FormError 365
    If AskUnload(Mode) Then done = UnloadAsked()
End Sub

' The window goes, and those of the controls with it.
Friend Sub TearDown()
    Dim h As LongLong, c As Control, i As Long, back As LongLong, was As Boolean
    back = mBackTo
    EndModal
    If mShown Then VisibleForms = VisibleForms - 1: If ProjectCarried Then CountShown -1
    was = mShown
    mShown = False
    ForgetFocus ObjPtr(Me)
    For Each c In mList
        ForgetFocus ObjPtr(c)
    Next
    If ControlProc <> 0 Then
        ' (nobody is to see how the UserControls go)
        If was Then If (Styles() And &H40000000) = 0 Then Win32.ShowWindow Handle, 0
        For i = 1 To mList.Count
            Set c = mList.At(i)
            c.Closing
        Next
    End If
    If LinkProc <> 0 Then LinkTells 5, 0
    h = Handle
    Handle = 0
    mState = 0
    mFocused = 0
    If h <> 0 Then CloseWindow h
    If ProjectCarried Then If ControlProc <> 0 Then Win32.CallWindowProcW ControlProc, 0, 2, 0, 0        ' Components.LeavingGone
    If Not mMenus Is Nothing Then mMenus.Finish: Set mMenus = Nothing
    For i = mList.Count To 1 Step -1
        Set c = mList.At(i)
        c.FormGone
        c.BindEnd
        If c.ByCode Then
            mList.TakeOut i
            If ProjectCarried Then CarryOff ObjPtr(c)
        End If
    Next
    If back <> 0 Then If Win32.IsWindowVisible(back) <> 0 Then Win32.SetActiveWindow back
    For i = 1 To Loaded.Count
        If Loaded.At(i) Is Me Then
            If ProjectCarried Then CountForm Me, False
            Loaded.TakeOut i
            Exit For
        End If
    Next
    If ProjectCarried Then
        StopsFor ObjPtr(Me), 0, False
        CarryFree ObjPtr(Me)
    End If
End Sub

' ---------------------------------------------------------------- showing

' Shows the window as WindowState says; Resize comes the first time.
Friend Sub ShowNow()
    Dim how As Long
    If mShown Then Exit Sub
    If ModalForm <> 0 And Not mModal Then FormError 401
    If Not mPlaced And (mStart = 1 Or mStart = 2) Then PutInMiddle
    mPlaced = True
    mShown = True
    VisibleForms = VisibleForms + 1
    If ProjectCarried Then CountShown 1
    how = 5                                                       ' SW_SHOW
    If mWinState = 1 And Win32.IsIconic(Handle) = 0 Then how = 2
    If mWinState = 2 And Win32.IsZoomed(Handle) = 0 Then how = 3
    If mWinState = 0 And (Win32.IsIconic(Handle) <> 0 Or Win32.IsZoomed(Handle) <> 0) Then how = 9
    mHold = True
    If [@Handled]("Form", "Move") Then mSeenX = PlaceNow(0): mSeenY = PlaceNow(1)
    If OleProc <> 0 Then Win32.CallWindowProcW OleProc, TopForm.Handle, 1, 0, 0        ' things can be dropped on it
    If Not mTold Then TellControls
    ShowWindowAs how
    If how = 9 Then StayNormal
    mHold = False
    SizeSeen
End Sub

' Windows restores a window that was maximized before it was minimized to maximized; WindowState = 0 means normal.
Private Sub StayNormal()
    If Handle <> 0 Then If Win32.IsZoomed(Handle) <> 0 Then Win32.ShowWindow Handle, 9
End Sub

Private Sub CountShown(ByVal More As Long)
    Dim n As Long
    n = AtomicAdd(ShownForms, More)
End Sub

Private Sub HideNow()
    Dim back As LongLong
    If Not mShown Then Exit Sub
    mShown = False
    VisibleForms = VisibleForms - 1
    If ProjectCarried Then CountShown -1
    back = mBackTo
    EndModal
    HideWindow
    If back <> 0 Then If Win32.IsWindowVisible(back) <> 0 Then Win32.SetActiveWindow back
End Sub

' StartUpPosition 1 and 2.
Friend Sub PutInMiddle()
    Dim r(0 To 3) As Long, o(0 To 3) As Long, f As Form
    Win32.GetWindowRect Handle, VarPtr(r(0))
    Set f = FormObject(mOwner)
    If mStart = 1 And Not f Is Nothing Then
        Win32.GetWindowRect f.Handle, VarPtr(o(0))
    Else
        o(2) = Win32.GetSystemMetrics(0): o(3) = Win32.GetSystemMetrics(1)
    End If
    Win32.SetWindowPos Handle, 0, (o(0) + o(2) - r(2) + r(0)) \ 2, (o(1) + o(3) - r(3) + r(1)) \ 2, 0, 0, 21
End Sub

' Its size or state may have changed: Resize.
Private Sub SizeSeen()
    Dim w As Long, h As Long, s As Long
    If Handle = 0 Then Exit Sub
    w = mSeenW: h = mSeenH
    ReadArea
    If Win32.IsIconic(Handle) <> 0 Then s = 1 Else If Win32.IsZoomed(Handle) <> 0 Then s = 2
    If mShown Then mWinState = s
    If w = mSeenW And h = mSeenH And s = mSeenState And (mSeen Or Not mShown) Then Exit Sub
    mSeenState = s
    If mShown Then mSeen = True
    If DocksFirst Then DockAll
    mBusy = mBusy + 1
    RaiseEvent Resize
    mBusy = mBusy - 1
    If Not DocksFirst Then DockAll
End Sub

' It may stand at another place: Move.
Private Sub PlaceSeen()
    Dim x As Long, y As Long
    If Win32.IsIconic(Handle) <> 0 Then Exit Sub
    x = PlaceNow(0): y = PlaceNow(1)
    If x = mSeenX And y = mSeenY Then Exit Sub
    mSeenX = x: mSeenY = y
    If mShown And Not mHold Then RaiseEvent Move
End Sub

' The user moves or sizes it to the rectangle at Place, holding its Edge (WMSZ_...: 1 left, 2 right, 3 top, 6 bottom, 4, 5, 7 and 8 the corners;
' 0 or 9 all of it). True: the program wants another one. When it gives another size the side that is held yields, not the one opposite.
Private Function Pulled(ByVal Edge As Long, ByVal Place As LongLong) As Boolean
    Dim r(0 To 3) As Long, p(0 To 1) As Long, n(0 To 3) As Long, s(0 To 3) As Single, i As Long
    MemCopy VarPtr(r(0)), Place, 16
    Origin p
    r(2) = r(2) - r(0): r(3) = r(3) - r(1): r(0) = r(0) - p(0): r(1) = r(1) - p(1)
    For i = 0 To 3
        s(i) = ToTwips(r(i))
    Next
    RaiseEvent Sizing(s(0), s(1), s(2), s(3))
    If Handle = 0 Then Exit Function
    For i = 0 To 3
        n(i) = r(i)
        If s(i) <> ToTwips(r(i)) Then n(i) = ToPixels(s(i)): If n(i) <> r(i) Then Pulled = True
    Next
    If Not Pulled Then Exit Function
    For i = 0 To 1
        If n(i + 2) < 0 Then n(i + 2) = 0
        If IIf(i = 0, Edge = 1 Or Edge = 4 Or Edge = 7, Edge >= 3 And Edge <= 5) Then
            If n(i) = r(i) Then n(i) = r(i) + r(i + 2) - n(i + 2) Else If n(i + 2) = r(i + 2) Then n(i + 2) = r(i) + r(i + 2) - n(i)
        End If
    Next
    n(0) = n(0) + p(0): n(1) = n(1) + p(1): n(2) = n(2) + n(0): n(3) = n(3) + n(1)
    MemCopy Place, VarPtr(n(0)), 16
End Function

' The menus that its window shows now.
Friend Function BarShown() As MenuBar
    Set BarShown = mMenus
End Function

' The controls that keep to an edge (Align): those above and below take the whole width, the others the height between them.
Friend Sub DockAll()
    Dim c As Control, x1 As Long, y1 As Long, x2 As Long, y2 As Long, pass As Long, order() As LongLong, n As Long, i As Long
    If mDocking Or Handle = 0 Then Exit Sub
    mDocking = True
    ReDim order(0 To mList.Count)
    For Each c In mList
        If c.BoxAddress = ObjPtr(Me) And c.DockedAt <> 0 Then
            i = n
            Do While i > 0
                If ControlAt(order(i - 1)).DockRank <= c.DockRank Then Exit Do
                order(i) = order(i - 1)
                i = i - 1
            Loop
            order(i) = ObjPtr(c)
            n = n + 1
        End If
    Next
    x2 = ToTwips(mSeenW): y2 = ToTwips(mSeenH)
    For pass = 1 To 2
        For i = 0 To n - 1
            Set c = ControlAt(order(i))
            Select Case c.DockedAt
            Case 1
                If pass = 1 Then c.Dock x1, y1, x2 - x1, c.TwipsHeight: If c.OwnShown Then y1 = y1 + c.TwipsHeight
            Case 2
                If pass = 1 Then c.Dock x1, y2 - c.TwipsHeight, x2 - x1, c.TwipsHeight: If c.OwnShown Then y2 = y2 - c.TwipsHeight
            Case 3
                If pass = 2 Then c.Dock x1, y1, c.TwipsWidth, IIf(y2 > y1, y2 - y1, 0): If c.OwnShown Then x1 = x1 + c.TwipsWidth
            Case 4
                If pass = 2 Then c.Dock x2 - c.TwipsWidth, y1, c.TwipsWidth, IIf(y2 > y1, y2 - y1, 0): If c.OwnShown Then x2 = x2 - c.TwipsWidth
            End Select
        Next
    Next
    RestArea x1, y1, x2, y2
    mDocking = False
End Sub

' The place in that order for a control that is aligned now: the last.
Friend Function NextDock() As Long
    mDocks = mDocks + 1
    NextDock = mDocks
End Function

Friend Property Get Items() As Collection
    Set Items = mList
End Property

Friend Property Get ArrayList() As Collection
    Set ArrayList = mArrays
End Property

Friend Property Get Menus() As MenuBar
    Set Menus = mMenus
End Property

Friend Property Set Menus(ByVal NewBar As MenuBar)
    Set mMenus = NewBar
End Property

Friend Property Get HasMenus() As Boolean
    HasMenus = Not mMenus Is Nothing
End Property

' The keys of a menu's shortcut.
Friend Function Shortcut(ByVal Keys As Long) As Boolean
    Dim b As MenuBar
    Set b = mMenus
    Shortcut = b.Shortcut(Keys)
End Function

Friend Property Get IsContainer() As Boolean
    IsContainer = True
End Property

Friend Function BoxUnder(ByVal X As Long, ByVal Y As Long) As Control
    Set BoxUnder = mBoard.BoxAt(X, Y)
End Function

Friend Sub PressGone()
    mBoard.PressGone
End Sub

Friend Sub BoxGone(ByVal Address As LongLong)
    mBoard.Forget Address
End Sub

Friend Sub GroundChanged()
    If Handle <> 0 Then mBoard.Wipe True
End Sub

Friend Sub Cleared()
    If Handle <> 0 Then mBoard.Wipe False
End Sub

Friend Sub RaisePaint()
    mBusy = mBusy + 1
    RaiseEvent Paint
    mBusy = mBusy - 1
End Sub

' The icon in the title and on the taskbar.
Private Sub ShowIcon()
    DropIcons
    If mIcon Is Nothing Then Exit Sub
    mIconBig = mIcon.IconOf(Win32.GetSystemMetrics(11))           ' SM_CXICON, SM_CXSMICON
    mIconSmall = mIcon.IconOf(Win32.GetSystemMetrics(49))
    If Handle = 0 Then Exit Sub
    Win32.SendMessageW Handle, 128, 1, IIf(mIconBig <> 0 Or mIcon.IsEmpty, mIconBig, mIcon.Handle)     ' WM_SETICON
    Win32.SendMessageW Handle, 128, 0, IIf(mIconSmall <> 0 Or mIcon.IsEmpty, mIconSmall, mIcon.Handle)
End Sub

Private Sub DropIcons()
    If mIconBig <> 0 Then Win32.DestroyIcon mIconBig
    If mIconSmall <> 0 Then Win32.DestroyIcon mIconSmall
    mIconBig = 0: mIconSmall = 0
End Sub

' It waits for the modal form at Modal, which another thread has, or no longer.
Friend Sub Block(ByVal Modal As LongLong, ByVal Waits As Boolean)
    StopsFor ObjPtr(Me), Modal, Waits
    EnabledChanged
End Sub

#If GtkControls Then
' The same for a modal form that GTK draws.
Friend Sub GtkHold(ByVal Waits As Boolean)
    If Waits Then mGtkHolds = mGtkHolds + 1 Else mGtkHolds = mGtkHolds - 1
    EnabledChanged
End Sub
#End If

' It waits for a modal form: the newest one of its thread blocks every other form, also an older modal one.
Private Function Blocked() As Boolean
#If GtkControls Then
    If mGtkHolds > 0 Then Blocked = True: Exit Function
#End If
    Blocked = ModalForm <> 0 And ModalForm <> ObjPtr(Me)
    If ProjectCarried Then If Stopped(ObjPtr(Me)) Then Blocked = True
End Function

Friend Property Get ModalBefore() As LongLong
    ModalBefore = mModalWas
End Property

Friend Property Let ModalBefore(ByVal NewForm As LongLong)
    mModalWas = NewForm
End Property

Private Sub StartModal()
    Dim f As Form
    mModalWas = ModalForm
    mBackTo = Win32.GetActiveWindow()
    ModalForm = ObjPtr(Me)
    mModal = True
    If OthersAtModal <> 0 Then ObjDefault OthersAtModal, 1, VarPtr(mOthers)
    For Each f In Loaded
        f.EnabledChanged
    Next
End Sub

Private Sub EndModal()
    Dim f As Form, n As LongLong
    mBackTo = 0
    If Not mModal Then Exit Sub
    mModal = False
    ' (it need not be the newest: one shown after it may still be open, and goes back to the one before it then)
    If ModalForm = ObjPtr(Me) Then
        ModalForm = mModalWas
    Else
        Set f = FormObject(ModalForm)
        Do Until f Is Nothing
            If f.ModalBefore = ObjPtr(Me) Then f.ModalBefore = mModalWas: Exit Do
            Set f = FormObject(f.ModalBefore)
        Loop
    End If
    If OthersAtModal <> 0 Then ObjDefault OthersAtModal, 2, VarPtr(mOthers)
    For Each f In Loaded
        f.EnabledChanged
    Next
    If ProjectCarried Then
        n = ModalStops(ObjPtr(Me), 0)
        If n <> 0 Then
            Set f = FormObject(n)
            ObjRelease n
            If f.IsLoaded Then f.Block ObjPtr(Me), False
            Set f = Nothing
        End If
        WordDue ObjPtr(Me)
    End If
End Sub

Friend Sub InkChanged()
End Sub

Friend Sub EnabledChanged()
    Dim yes As Long
    If Handle = 0 Then Exit Sub
    If IsOn And Not Blocked Then yes = 1
    If Win32.IsWindowEnabled(Handle) <> yes Then Win32.EnableWindow Handle, yes
End Sub

Friend Property Get OwnerAt() As LongLong
    OwnerAt = mOwner
End Property

' ---------------------------------------------------------------- the controls

' Made with the form, they stand as in VB6: in each container first those with a window, each followed by what is on it, then those without one, then menus.
Friend Sub AddControl(ByVal Box As Control)
    Dim c As Control, i As Long, at As Long, past As Boolean, box_ As LongLong
    If ProjectCarried Then CarryOn ObjPtr(Box), ObjPtr(Me), HomeNumber
    If Box.TakesTab Then mMade = mMade + 1
    box_ = Box.BoxAddress
    past = (mState <> 1 Or box_ = ObjPtr(Me))
    For Each c In mList
        i = i + 1
        If c Is Box Then Exit Sub
        If mState = 1 And at = 0 Then
            If Not past Then
                past = (ObjPtr(c) = box_)
            ElseIf c.BoxAddress = box_ Then
                If c.ListRank > Box.ListRank Then at = i
            ElseIf box_ <> ObjPtr(Me) Then
                If Not c.StandsIn(box_) Then at = i
            End If
        End If
    Next
    mList.Put Box, at
End Sub

' A control turned out to need no TabIndex.
Friend Sub LessTabs()
    mMade = mMade - 1
End Sub

' A control that the program made goes: the focus moves on. Error 365 when others stand on it.
Friend Sub DropControl(ByVal Box As Control)
    Dim c As Control, i As Long
    For Each c In mList
        If c.BoxAddress = ObjPtr(Box) Then FormError 365
    Next
    Box.Vanish
    Box.BindEnd
    If mFocused = ObjPtr(Box) Then mFocused = 0
    For i = 1 To mList.Count
        If mList.At(i) Is Box Then mList.TakeOut i: Exit For
    Next
    If ProjectCarried Then CarryOff ObjPtr(Box)
    RenumberTabs 0, -1
    ShowDefaults
    If Box.DockedAt <> 0 Then DockAll
End Sub

' The control at Address if it is still on the form.
Friend Function StillOn(ByVal Address As LongLong) As Control
    Dim c As Control
    For Each c In mList
        If ObjPtr(c) = Address Then Set StillOn = c: Exit Function
    Next
End Function

' A control goes to another form, as it is.
Friend Sub LetGo(ByVal Box As Control)
    Dim i As Long
    If mFocused = ObjPtr(Box) Then mFocused = 0
    For i = 1 To mList.Count
        If mList.At(i) Is Box Then mList.TakeOut i: Exit For
    Next
End Sub

Friend Sub AddArray(ByVal NewOne As ControlArray)
    mArrays.Put NewOne
End Sub

' The control array Name, or Nothing.
Friend Function ArrayNamed(ByVal Name As String) As ControlArray
    Dim a As ControlArray
    For Each a In mArrays
        If StrComp(a.OwnName, Name, vbTextCompare) = 0 Then Set ArrayNamed = a: Exit Function
    Next
End Function

' The control Name that is in no array, or Nothing.
Friend Function ControlNamed(ByVal Name As String) As Control
    Dim c As Control
    For Each c In mList
        If c.ElementIndex < 0 Then If StrComp(c.OwnName, Name, vbTextCompare) = 0 Then Set ControlNamed = c: Exit Function
    Next
End Function

' How many have a TabIndex so far.
Friend Function TabCount() As Long
    Dim c As Control, n As Long
    If mState = 1 Then TabCount = mMade: Exit Function
    For Each c In mList
        If c.TakesTab Then n = n + 1
    Next
    TabCount = n
End Function

' The controls' addresses in the order of TabIndex; returns how many.
Private Function InTabOrder(List() As LongLong) As Long
    Dim c As Control, n As Long, i As Long
    ReDim List(0 To mList.Count)
    For Each c In mList
        If c.TakesTab Then
            i = n
            Do While i > 0
                If ControlAt(List(i - 1)).OwnTab <= c.OwnTab Then Exit Do
                List(i) = List(i - 1)
                i = i - 1
            Loop
            List(i) = ObjPtr(c)
            n = n + 1
        End If
    Next
    InTabOrder = n
End Function

' TabIndex 0, 1, 2 ... again; the control Moved (0: none) comes at place Place.
Private Sub RenumberTabs(ByVal Moved As LongLong, ByVal Place As Long)
    Dim list() As LongLong, n As Long, i As Long, k As Long
    n = InTabOrder(list)
    If Moved <> 0 And Place > n - 1 Then Place = n - 1
    For i = 0 To n - 1
        If Moved <> 0 And k = Place Then k = k + 1
        If list(i) <> Moved Then ControlAt(list(i)).OwnTab = k: k = k + 1
    Next
    If Moved <> 0 Then ControlAt(Moved).OwnTab = Place
End Sub

Friend Sub MoveTab(ByVal Box As Control, ByVal Place As Long)
    RenumberTabs ObjPtr(Box), Place
End Sub

' The next (or previous) control that Tab stops at, after From (0: from the start); Nothing when there is no other, or (Once) none up to the end.
Private Function NextStop(ByVal From As LongLong, ByVal Back As Boolean, Optional ByVal Once As Boolean) As Control
    Dim list() As LongLong, n As Long, i As Long, k As Long, c As Control
    n = InTabOrder(list)
    If n = 0 Then Exit Function
    If Back Then k = n Else k = -1
    For i = 0 To n - 1
        If list(i) = From Then k = i
    Next
    For i = 1 To n
        If Back Then k = k - 1 Else k = k + 1
        If Once And (k < 0 Or k >= n) Then Exit Function
        If k < 0 Then k = n - 1
        If k >= n Then k = 0
        If list(k) <> From Then
            Set c = ControlAt(list(k))
            If c.StopsTab And c.CanFocus() Then Set NextStop = c: Exit Function
        End If
    Next
End Function

' The control that has the focus when the form has it.
Private Function FocusTarget() As Control
    Dim c As Control
    Set c = ControlAt(mFocused)
    If Not c Is Nothing Then If Not c.CanFocus() Then Set c = Nothing
    If c Is Nothing Then Set c = FirstStop()
    Set FocusTarget = c
End Function

Friend Function FirstStop() As Control
    Set FirstStop = NextStop(0, False)
End Function

Friend Function LastStop() As Control
    Set LastStop = NextStop(0, True)
End Function

' The stop after From: of a UserControl the next one on its form, unless that has none.
Private Function StopAfter(ByVal From As LongLong, ByVal Back As Boolean, ByRef Where As Form) As Control
    Dim f As Form, c As Control, at As LongLong
    Set f = Me
    at = From
    Do
        Set c = f.Host()
        Set StopAfter = f.StopIn(at, Back, Not c Is Nothing)
        If Not StopAfter Is Nothing Then Set Where = f: Exit Function
        If c Is Nothing Then Exit Do
        at = ObjPtr(c)
        Set f = c.FormOf()
        If f Is Nothing Then Exit Function
    Loop
    If f.IsCarrier Then Exit Function                             ' (what comes next is the container's)
    Set Where = Me
    Set StopAfter = NextStop(From, Back)
End Function

Friend Function StopIn(ByVal From As LongLong, ByVal Back As Boolean, ByVal Once As Boolean) As Control
    Set StopIn = NextStop(From, Back, Once)
End Function

' From's neighbour gets the focus: False when there is none.
Friend Function FocusNext(ByVal From As Control, ByVal Back As Boolean) As Boolean
    Dim c As Control, f As Form
    Set c = StopAfter(ObjPtr(From), Back, f)
    If c Is Nothing Then Exit Function
    c.Enter Back
    FocusNext = True
End Function

' The first control on Box that Tab stops at gets the focus: False when there is none.
Friend Function FocusInside(ByVal Box As Control) As Boolean
    Dim list() As LongLong, n As Long, i As Long, c As Control, at As LongLong
    n = InTabOrder(list)
    For i = 0 To n - 1
        Set c = ControlAt(list(i))
        at = c.BoxAddress
        Do While at <> ObjPtr(Box) And at <> ObjPtr(Me)
            at = ControlAt(at).BoxAddress
        Loop
        If at = ObjPtr(Box) And c.StopsTab And c.CanFocus() Then c.Enter False: FocusInside = True: Exit Function
    Next
End Function

' An arrow key on a button: the next one of its group (OptionButton), else what Tab does.
Friend Function MoveByArrow(ByVal From As Control, ByVal Back As Boolean) As Boolean
    Dim list() As LongLong, n As Long, i As Long, k As Long, c As Control
    n = InTabOrder(list)
    For i = 0 To n - 1
        If list(i) = ObjPtr(From) Then k = i
    Next
    Do
        If Back Then k = k - 1 Else k = k + 1
        If k < 0 Or k >= n Then Exit Do
        Set c = ControlAt(list(k))
        If From.SameGroup(c) And c.CanFocus() Then
            MoveByArrow = True
            If MayLeave(c) Then If c.CanFocus() Then GiveFocus c.Handle
            Exit Function
        End If
    Loop
    ' (the next one that stands where From does, not on another container)
    k = -1
    For i = 0 To n - 1
        If list(i) = ObjPtr(From) Then k = i
    Next
    For i = 1 To n - 1
        If Back Then k = k - 1 Else k = k + 1
        If k < 0 Then k = n - 1
        If k >= n Then k = 0
        Set c = ControlAt(list(k))
        If c.BoxAddress = From.BoxAddress And c.StopsTab And c.CanFocus() Then
            MoveByArrow = True
            If MayLeave(c) Then If c.CanFocus() Then c.Enter Back
            Exit Function
        End If
    Next
End Function

' A control got the focus.
Friend Sub FocusOn(ByVal Box As Control)
    If mFocused <> 0 And mFocused <> ObjPtr(Box) Then ControlAt(mFocused).Leaves
    mFocused = ObjPtr(Box)
    ShowDefaults
    FocusHere
End Sub

' The user wants to go to Target: Validate of the control with the focus may keep it there.
Friend Function MayLeave(ByVal Target As Control) As Boolean
    MayLeave = AskLeft(Target)
End Function

Friend Function AskLeft(ByVal Target As Control) As Boolean
    Dim c As Control
    AskLeft = True
    Set c = ControlAt(mFocused)
    If c Is Nothing Or c Is Target Then Exit Function
    If Not Target.Validates Or Handle = 0 Then Exit Function
    If Not c.HasFocus() Then Exit Function
    AskLeft = c.RaiseValidate()
End Function

' Tab and the arrows on a button: True when the key was used.
Friend Function MoveFocus(ByVal From As Visual, ByVal Back As Boolean) As Boolean
    Dim c As Control, f As Form
    Set c = StopAfter(ObjPtr(From), Back, f)
    If c Is Nothing Then Exit Function
    MoveFocus = True
    If f.MayLeave(c) Then If c.CanFocus() Then c.Enter Back
End Function

' The controls in the order that Tab goes through them, those inside UserControls too.
Friend Sub Gather(List() As LongLong, ByRef Count As Long)
    Dim own() As LongLong, n As Long, i As Long
    n = InTabOrder(own)
    If Count + n > UBound(List) Then ReDim Preserve List(0 To (Count + n) * 2)
    For i = 0 To n - 1
        If Count > UBound(List) Then ReDim Preserve List(0 To Count * 2)
        List(Count) = own(i)
        Count = Count + 1
        ControlAt(own(i)).Gather List, Count
    Next
End Sub

' What has the focus, in a UserControl what has it there; 0 for nothing.
Friend Function DeepFocus() As LongLong
    If mFocused <> 0 Then DeepFocus = ControlAt(mFocused).DeepFocus()
End Function

' Alt with a letter: the next control after the one with the focus whose text underlines it. It is also clicked when it is the only one.
Friend Function AccessKey(ByVal Letter As Long) As Boolean
    Dim list() As LongLong, n As Long, i As Long, k As Long, c As Control, first As Control, count As Long, at As LongLong
    Letter = Letter And 65535
    If Letter = 0 Then Exit Function
    ReDim list(0 To 63)
    Gather list, n
    k = -1
    at = DeepFocus()
    For i = 0 To n - 1
        If list(i) = at Then k = i
    Next
    For i = 1 To n
        k = k + 1
        If k >= n Then k = 0
        Set c = ControlAt(list(k))
        If c.IsOpen() Then
            If c.HasLetter(Letter) Then
                count = count + 1
                If count = 1 Then Set first = c
            End If
        End If
    Next
    If count = 0 Then Exit Function
    AccessKey = True
    AccessNow = Letter
    If first.FormOf().MayLeave(first) Then first.AccessPressed count = 1
End Function

Friend Function DefaultButton() As Control
    Dim c As Control
    For Each c In mList
        If c.IsDefault Then Set DefaultButton = c: Exit Function
    Next
End Function

Friend Function CancelButton() As Control
    Dim c As Control
    For Each c In mList
        If c.IsCancel Then Set CancelButton = c: Exit Function
    Next
End Function

' Enter: the button with the focus, else the default one.
Friend Function EnterKey(ByVal From As Visual) As Boolean
    Dim c As Control
    If From.TakesEnter Then Set c = ControlAt(ObjPtr(From)) Else Set c = EnterButton()
    If c Is Nothing Then Exit Function
    If Not c.CanFocus() Then Exit Function
    EnterKey = True
    c.Press
End Function

Friend Function EscKey() As Boolean
    Dim c As Control
    Set c = CancelButton()
    If c Is Nothing Then Exit Function
    If Not c.CanFocus() Then Exit Function
    EscKey = True
    c.PressCancel
End Function

' The button that Enter would press has the thick border.
Friend Sub ShowDefaults()
    Dim c As Control, d As Control
    Set d = ControlAt(mFocused)
    If Not d Is Nothing Then If Not d.TakesEnter Then Set d = Nothing
    If d Is Nothing Then Set d = EnterButton()
    For Each c In mList
        c.ShowDefault c Is d
    Next
End Sub

' ZOrder of a control without a window.
Friend Sub OrderLabel(ByVal Box As Control, ByVal Front As Boolean)
    Dim c As Control, edge As Long
    For Each c In mList
        If c.BoxAddress = Box.BoxAddress Then
            If Front And c.Layer >= edge Then edge = c.Layer + 1
            If Not Front And c.Layer <= edge Then edge = c.Layer - 1
        End If
    Next
    Box.Layer = edge
End Sub

' ---------------------------------------------------------------- messages

Friend Function FormOf() As Form
    If Handle <> 0 Then Set FormOf = Me
End Function

Friend Property Get KeysFirst() As Boolean
    KeysFirst = mPreview
End Property

' A key for V on it: first to the forms and UserControls around that have KeyPreview, the outermost first. What: 0 KeyDown, 1 KeyPress, 2 KeyUp.
Friend Sub KeysAhead(ByVal V As Visual, ByVal What As Long, ByRef Key As Integer, ByRef Shift As Integer)
    Dim c As Control
    Set c = Host()
    If Not c Is Nothing Then c.FormOf().KeysAhead V, What, Key, Shift
    If Not mPreview Or V Is Me Or Key = 0 And Not c Is Nothing Then Exit Sub
    Select Case What
    Case 0: RaiseKeyDown Key, Shift
    Case 1: RaiseKeyPress Key
    Case 2: RaiseKeyUp Key, Shift
    End Select
End Sub

Friend Function MouseX(ByVal Pixels As Long) As Single
    MouseX = Units.PlaceX(ToTwips(Pixels))
End Function

Friend Function MouseY(ByVal Pixels As Long) As Single
    MouseY = Units.PlaceY(ToTwips(Pixels))
End Function

Friend Sub RaiseActivate()
    RaiseEvent Activate
End Sub

Friend Sub RaiseDeactivate()
    RaiseEvent Deactivate
End Sub

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    OnMessage = FormMessage(Msg, W, L, Result)
End Function

' The window's own menu opens: what this window cannot do is not in it.
Private Sub TrimMenu(ByVal Menu As LongLong)
    Dim s As LongLong
    s = Win32.GetWindowLongPtrW(Handle, -16)
    If (s And &H40000) = 0 Then Win32.RemoveMenu Menu, &HF000&, 0              ' WS_THICKFRAME: SC_SIZE
    If (s And &H20000) = 0 Then Win32.RemoveMenu Menu, &HF020&, 0              ' WS_MINIMIZEBOX: SC_MINIMIZE
    If (s And &H10000) = 0 Then Win32.RemoveMenu Menu, &HF030&, 0              ' WS_MAXIMIZEBOX: SC_MAXIMIZE
    If (s And &H30000) = 0 Then Win32.RemoveMenu Menu, &HF120&, 0              ' SC_RESTORE
End Sub

Friend Function BoardMessage(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong, ByRef Result As LongPtr) As Boolean
    BoardMessage = mBoard.Message(Msg, W, L, Result)
End Function

Friend Function FormMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim c As Control, b As MenuBar
    If Handle = 0 Then Exit Function
    Select Case Msg
    Case 5                                         ' WM_SIZE
        mBoard.Sized L
        If mState <> 1 And Not mHold Then SizeSeen
    Case 675
        FormMessage = mBoard.Message(Msg, W, L, Result)
    Case 7                                         ' WM_SETFOCUS
        Set c = FocusTarget()
        If c Is Nothing Then
            mFocused = 0
            FocusHere
            FocusCame Handle
        Else
            GiveFocus c.Handle
        End If
        FormMessage = True
    Case 15                                        ' WM_PAINT
        mBoard.Paint
        FormMessage = True
    Case 16                                        ' WM_CLOSE
        If mBusy = 0 And mState = 2 Then UnloadNow vbFormControlMenu
        FormMessage = True
    Case 29: FontTurn = FontTurn + 1               ' WM_FONTCHANGE
    Case 3                                         ' WM_MOVE
        If [@Handled]("Form", "Move") Then If mState = 2 Then PlaceSeen
    Case 532, 534                                  ' WM_SIZING, WM_MOVING
        If [@Handled]("Form", "Sizing") Then
            If Pulled(IIf(Msg = 532, W, 0), L) Then Result = 1: FormMessage = True
        End If
    Case 561: If [@Handled]("Form", "SizeMoveBegin") Then RaiseEvent SizeMoveBegin          ' WM_ENTERSIZEMOVE
    Case 562: If [@Handled]("Form", "SizeMoveEnd") Then RaiseEvent SizeMoveEnd              ' WM_EXITSIZEMOVE
    Case 529: If [@Handled]("Form", "MenuOpen") Then RaiseEvent MenuOpen                    ' WM_ENTERMENULOOP
    Case 530: If [@Handled]("Form", "MenuClose") Then RaiseEvent MenuClose                  ' WM_EXITMENULOOP
    Case 793                                       ' WM_APPCOMMAND
        If [@Handled]("Form", "AppCommand") Then
            RaiseEvent AppCommand((L \ 65536) And 4095, FormMessage)
            If FormMessage Then Result = 1
        End If
    Case 74                                        ' WM_COPYDATA
        If [@Handled]("Form", "DataReceived") Then DataCame W, L: Result = 1: FormMessage = True
    Case 736                                       ' WM_DPICHANGED
        If [@Handled]("Form", "DpiChanged") Then RaiseEvent DpiChanged(W And 65535)
    Case 287                                       ' WM_MENUSELECT
        If [@Handled]("Menu", "Highlight") Then
            If PopupForm <> 0 Then Set b = FormObject(PopupForm).Menus Else Set b = BarShown()
            If Not b Is Nothing Then b.Lit W, L
        End If
    Case 20                                        ' WM_ERASEBKGND
        If Not Surface.AutoRedraw Then Surface.Backdrop W
        Result = 1
        FormMessage = True
    Case 273                                       ' WM_COMMAND: a menu item, or a control
        If L <> 0 Then
            FormMessage = mBoard.Message(Msg, W, L, Result)
        ElseIf (W And &HFFFF0000^) = 0 And Not mMenus Is Nothing Then
            Set b = mMenus
            b.Chosen CLng(W)
            FormMessage = True
        End If
    Case 279                                       ' WM_INITMENUPOPUP
        If (L And &H10000) <> 0 Then
            TrimMenu W                             ' (the window's own menu)
        Else
            If PopupForm <> 0 Then Set b = FormObject(PopupForm).Menus Else Set b = mMenus
            If Not b Is Nothing Then b.Opening W
        End If
    Case 274                                       ' WM_SYSCOMMAND
        If (W And &HFFF0) = &HF010& And Not mCanMove Then FormMessage = True      ' SC_MOVE
        If (W And &HFFF0) = &HF180& Then Result = Rest(Handle, Msg, W, L): ClickedForHelp: FormMessage = True       ' SC_CONTEXTHELP
        If MenuKeyOver And (W And &HFFF0) = &HF100& Then MenuKeyOver = False: FormMessage = True       ' SC_KEYMENU
    Case Else
        If ForBoard(Msg) Then FormMessage = mBoard.Message(Msg, W, L, Result) Else FormMessage = SharedMessage(Msg, W, L, Result)
    End Select
End Function

' L: COPYDATASTRUCT.
Private Sub DataCame(ByVal W As LongLong, ByVal L As LongLong)
    Dim b() As Byte, n As Long, id As LongLong
    id = MemLongLong(L): n = MemLong(L + 8)
    If n > 0 Then
        ReDim b(0 To n - 1)
        MemCopy VarPtr(b(0)), MemLongLong(L + 16), n
    End If
    OtherWindows.DataTaken W, L
    RaiseEvent DataReceived(id, b)
End Sub

' The "?" pointer is done. Windows sends no WM_HELP for a click on the form itself, but leaves the click waiting; a Label is part of the form.
Private Sub ClickedForHelp()
    Dim m(0 To 5) As LongLong, p(0 To 1) As Long, i(0 To 4) As LongLong
    If Handle = 0 Then Exit Sub
    If Win32.PeekMessageW(VarPtr(m(0)), Handle, 513, 513, 1) = 0 Then Exit Sub                 ' WM_LBUTTONDOWN
    p(0) = PlaceIn(m(3), 0): p(1) = PlaceIn(m(3), 16)
    Win32.ClientToScreen Handle, VarPtr(p(0))
    i(0) = 40 + 4294967296^: i(2) = Handle                                ' HELPINFO, HELPINFO_WINDOW
    MemLongLong(VarPtr(i(4))) = MemLongLong(VarPtr(p(0)))
    Win32.SendMessageW Handle, 83, 0, VarPtr(i(0))                        ' WM_HELP
End Sub

' ---------------------------------------------------------------- the members

Public Property Get Controls() As ControlList
Attribute Controls.VB_UserMemId = 0
    Dim s As ControlList
    Ready
    Set s = New ControlList
    s.Start ObjPtr(Me)
    Set Controls = s
End Property

Public Property Get Count() As Long
    Ready
    Count = mList.Count
End Property

Public Property Get ActiveControl() As Control
    Ready
    Set ActiveControl = ControlAt(mFocused)
End Property

Public Property Get hWnd() As LongPtr
    Ready
    hWnd = Handle
End Property

Public Property Get Icon() As StdPicture
    Ready
    If mIcon Is Nothing Then
        Set mIcon = New StdPicture
        mIcon.TakeIcon ProgramIcon(), Win32.GetSystemMetrics(11)
    End If
    Set Icon = mIcon
End Property

Public Property Set Icon(ByVal NewIcon As StdPicture)
    Ready
    Set mIcon = IconOrNone(NewIcon)
    ShowIcon
End Property

Public Property Let Icon(ByVal NewIcon As StdPicture)
    Set Icon = NewIcon
End Property

Public Property Get Caption() As String
    Ready
    Caption = mTitle
End Property

Public Property Let Caption(ByVal NewCaption As String)
    Dim had As Long, r(0 To 3) As Long, s As Long
    Ready
    had = Styles()
    mTitle = NewCaption
    If Handle = 0 Then Exit Property
    Win32.SetWindowTextW Handle, StrPtr(NewCaption & "")
    s = Styles()
    If s = had Or mBorder <> mStyleNow Then Exit Property
    ' a title comes or goes: the client area keeps its size
    Win32.GetClientRect Handle, VarPtr(r(0))
    Win32.AdjustWindowRectEx VarPtr(r(0)), s, 0, ExStyles()
    Win32.SetWindowLongPtrW Handle, -16, (Win32.GetWindowLongPtrW(Handle, -16) And Not &H400000) Or (s And &H400000)
    Win32.SetWindowPos Handle, 0, 0, 0, r(2) - r(0), r(3) - r(1), 54
End Property

' The window's place on the screen (a child's: on the MDI form) in pixels: 0 left, 1 top, 2 width, 3 height.
Private Function PlaceNow(ByVal Which As Long) As Long
    Dim r(0 To 3) As Long, p(0 To 1) As Long
    Origin p
    Win32.GetWindowRect Handle, VarPtr(r(0))
    If Which < 2 Then PlaceNow = r(Which) - p(Which) Else PlaceNow = r(Which) - r(Which - 2)
End Function

' Error 384 for a minimized or maximized one.
Private Sub Movable()
    Ready
    If mShown And mWinState <> 0 Then FormError 384
End Sub

Private Sub PutPlace(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
    If X <> PlaceNow(0) Or Y <> PlaceNow(1) Then mPlaced = True
    Win32.SetWindowPos Handle, 0, X, Y, W, H, 20
End Sub

Public Property Get Left() As Single
    Ready
    Left = ToTwips(PlaceNow(0))
End Property

Public Property Let Left(ByVal NewLeft As Single)
    Movable
    PutPlace ToPixels(NewLeft), PlaceNow(1), PlaceNow(2), PlaceNow(3)
End Property

Public Property Get Top() As Single
    Ready
    Top = ToTwips(PlaceNow(1))
End Property

Public Property Let Top(ByVal NewTop As Single)
    Movable
    PutPlace PlaceNow(0), ToPixels(NewTop), PlaceNow(2), PlaceNow(3)
End Property

Public Property Get Width() As Single
    Ready
    Width = ToTwips(PlaceNow(2))
End Property

Public Property Let Width(ByVal NewWidth As Single)
    Movable
    PutPlace PlaceNow(0), PlaceNow(1), SizeToPixels(NewWidth), PlaceNow(3)
End Property

Public Property Get Height() As Single
    Ready
    Height = ToTwips(PlaceNow(3))
End Property

Public Property Let Height(ByVal NewHeight As Single)
    Movable
    PutPlace PlaceNow(0), PlaceNow(1), PlaceNow(2), SizeToPixels(NewHeight)
End Property

Public Sub Move(ByVal Left As Single, Optional Top As Variant, Optional Width As Variant, Optional Height As Variant)
    Dim y As Long, w As Long, h As Long
    Movable
    y = PlaceNow(1): w = PlaceNow(2): h = PlaceNow(3)
    If Not IsMissing(Top) Then y = ToPixels(CSng(Top))
    If Not IsMissing(Width) Then w = ToPixels(MoveSize(Width))
    If Not IsMissing(Height) Then h = ToPixels(MoveSize(Height))
    PutPlace ToPixels(Left), y, w, h
End Sub

Friend Property Let ClientLeft(ByVal Twips As Long)
    mFirstX = Twips
End Property

Friend Property Let ClientTop(ByVal Twips As Long)
    mFirstY = Twips
End Property

Friend Property Let ClientWidth(ByVal Twips As Long)
    mFirstW = Twips
    Units.SetArea ToTwips(ToPixels(mFirstW)), ToTwips(ToPixels(mFirstH))
End Property

Friend Property Let ClientHeight(ByVal Twips As Long)
    mFirstH = Twips
    Units.SetArea ToTwips(ToPixels(mFirstW)), ToTwips(ToPixels(mFirstH))
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mBorder
End Property

' (Once there is a window it keeps its frame, as in VB6.)
Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 5 Then RaiseNumber 380
    mBorder = NewStyle
End Property

Public Property Get ControlBox() As Boolean
    Ready
    ControlBox = mBox
End Property

Friend Property Let ControlBox(ByVal NewBox As Boolean)
    mBox = NewBox
End Property

Public Property Get MinButton() As Boolean
    Ready
    MinButton = mMin
End Property

Friend Property Let MinButton(ByVal NewButton As Boolean)
    mMin = NewButton
End Property

Public Property Get MaxButton() As Boolean
    Ready
    MaxButton = mMax
End Property

Friend Property Let MaxButton(ByVal NewButton As Boolean)
    mMax = NewButton
End Property

Public Property Get Moveable() As Boolean
    Ready
    Moveable = mCanMove
End Property

Friend Property Let Moveable(ByVal NewValue As Boolean)
    mCanMove = NewValue
End Property

Public Property Get ShowInTaskbar() As Boolean
    Ready
    ShowInTaskbar = mBar
End Property

Friend Property Let ShowInTaskbar(ByVal NewValue As Boolean)
    mBar = NewValue
End Property

Public Property Get StartUpPosition() As Integer
    Ready
    StartUpPosition = mStart
End Property

Friend Property Let StartUpPosition(ByVal NewPosition As Integer)
    If NewPosition < 0 Or NewPosition > 3 Then RaiseNumber 380
    mStart = NewPosition
End Property

Public Property Get WindowState() As Integer
    Ready
    WindowState = mWinState
End Property

Public Property Let WindowState(ByVal NewState As Integer)
    Ready
    If NewState < 0 Or NewState > 2 Then RaiseNumber 380
    If NewState = mWinState Then Exit Property
    mWinState = NewState
    If Not mShown Then Exit Property
    If NewState = 0 And Win32.IsIconic(Handle) <> 0 Then
        mHold = True
        Win32.ShowWindow Handle, 9
        StayNormal
        mHold = False
        SizeSeen
    Else
        Win32.ShowWindow Handle, Choose(NewState + 1, 9, 6, 3)                 ' SW_RESTORE, SW_MINIMIZE, SW_MAXIMIZE
    End If
End Property

Public Property Get Visible() As Boolean
    Ready
    Visible = mShown
End Property

Public Property Let Visible(ByVal NewVisible As Boolean)
    Ready
    If mState = 1 Then
        mShowFirst = NewVisible
    ElseIf NewVisible Then
        ShowNow
    Else
        HideNow
    End If
End Property

Public Property Get KeyPreview() As Boolean
    Ready
    KeyPreview = mPreview
End Property

Public Property Let KeyPreview(ByVal NewPreview As Boolean)
    Ready
    mPreview = NewPreview
End Property

Public Property Get ClipControls() As Boolean
    Ready
    ClipControls = mClip
End Property

Public Property Let ClipControls(ByVal NewClip As Boolean)
    Ready
    mClip = NewClip
    If IsMaking Then mSpares = NewClip                            ' (later it only changes what Paint draws on, as VB6)
End Property

Friend Property Get PaintsAll() As Boolean
    PaintsAll = mClip
End Property

' (A form whose .frm says that it is one extends ChildForm.)
Public Property Get MDIChild() As Boolean
    Ready
End Property

Friend Property Let MDIChild(ByVal NewChild As Boolean)
End Property

Public Property Get PaletteMode() As Integer
    Ready
    PaletteMode = mPalette Xor FirstPalette()
End Property

Public Property Let PaletteMode(ByVal NewMode As Integer)
    Ready
    ' (a UserControl may also have none and that of its container, and has the latter at first)
    If NewMode < 0 Or NewMode > 2 And (NewMode > 4 Or FirstPalette() = 0) Then RaiseNumber 380
    mPalette = NewMode Xor FirstPalette()
End Property

Friend Function FirstPalette() As Integer
End Function

' Palettes are of screens with 256 colors: a bitmap is only kept, another picture is none.
Public Property Get Palette() As StdPicture
    Ready
    If mColors Is Nothing Then Set Palette = NoPicture() Else Set Palette = mColors
End Property

Public Property Set Palette(ByVal NewPicture As StdPicture)
    Ready
    Set mColors = Nothing
    If Not NewPicture Is Nothing Then If NewPicture.Type = 1 Then Set mColors = NewPicture      ' vbPicTypeBitmap
End Property

Public Property Let Palette(ByVal NewPicture As StdPicture)
    Set Palette = NewPicture
End Property

Public Property Get LinkTopic() As String
    Ready
    LinkTopic = mTopic
End Property

Public Property Let LinkTopic(ByVal NewTopic As String)
    Ready
    If mTopic <> NewTopic Then If mLink <> 0 Then DdeClose ObjPtr(Me), True
    mTopic = NewTopic
End Property

Public Property Get LinkMode() As Integer
    Ready
    LinkMode = mLink
End Property

Public Property Let LinkMode(ByVal NewMode As Integer)
    Ready
    If NewMode < 0 Or NewMode > 1 Then RaiseNumber 380
    If NewMode = mLink Then Exit Property
    mLink = NewMode
    If mLink = 1 Then DdeStart ObjPtr(Me) Else DdeClose ObjPtr(Me), False
End Property

' What a source hears (DdeSource): 1 LinkOpen, 2 LinkClose, 3 LinkError with its number, 4 LinkExecute.
Friend Sub LinkSays(ByVal What As Long, ByVal Text As String, ByRef Cancel As Integer)
    Dim s As String
    s = Text
    Select Case What
    Case 1: RaiseEvent LinkOpen(Cancel)
    Case 2: RaiseEvent LinkClose
    Case 3: RaiseEvent LinkError(Val(Text))
    Case 4: RaiseEvent LinkExecute(s, Cancel)
    End Select
End Sub

Friend Property Let NegotiateMenus(ByVal NewValue As Boolean)
    mOwnMenus = Not NewValue
End Property

' An object that is active in place may put its menus into the bar: only a form with a bar has room for them.
Friend Property Get SharesMenus() As Boolean
    If Not mOwnMenus And Not mMenus Is Nothing Then SharesMenus = mMenus.IsSeen
End Property

Public Property Get WhatsThisButton() As Boolean
    Ready
    WhatsThisButton = mAskButton
End Property

Friend Property Let WhatsThisButton(ByVal NewValue As Boolean)
    mAskButton = NewValue
End Property

Public Property Get WhatsThisHelp() As Boolean
    Ready
    WhatsThisHelp = mAskHelp
End Property

Friend Property Let WhatsThisHelp(ByVal NewValue As Boolean)
    mAskHelp = NewValue
End Property

' The mouse gets a "?": the control that is clicked next shows its topic (WhatsThisHelpID).
Public Sub WhatsThisMode()
    Ready
    Win32.SendMessageW Handle, 274, &HF180&, 0     ' WM_SYSCOMMAND, SC_CONTEXTHELP
End Sub

' Shows the form. Modal: the statement after Show runs when the form is hidden or unloaded.
Public Sub Show(Optional Modal As Variant, Optional OwnerForm As Variant)
    Dim isModal As Boolean, f As Form
    If ProjectCarried Then
        ' (this itself is not carried: see ShowAway)
        If Not IsMissing(Modal) Then isModal = CBool(Modal)
        If isModal Then If ShowAway(OwnerForm) Then Exit Sub
        ShowHere isModal, OwnerForm
        Exit Sub
    End If
    If Not IsMissing(Modal) Then isModal = CBool(Modal)
    If Not IsMissing(OwnerForm) Then
        If Not OwnerForm Is Nothing Then
            If Not TypeOf OwnerForm Is Form Then RaiseNumber 5
            Set f = OwnerForm
        End If
    End If
    Ready
    If mState = 0 Then FormError 364               ' (Load unloaded it)
    If isModal Then CheckModal
    If isModal And mShown Then FormError 400
    If Not isModal And ModalForm <> 0 And Not mModal Then FormError 401
#If GtkControls Then
    If Not isModal And GtkModal <> 0 And Not mModal Then FormError 401
#End If
    If Not f Is Nothing Then
        f.Ready
        If ParentNow() = MainWindow Then
            mOwner = ObjPtr(f)
            Win32.SetWindowLongPtrW Handle, -8, f.TopForm.Handle  ' GWLP_HWNDPARENT
        End If
    End If
    If isModal Then StartModal
    If mShown Then
        ComeForward
        Exit Sub
    End If
    ShowNow
    Do While mModal
        NextMessage
    Loop
End Sub

' Show in a program with threads, on the form's own one.
Friend Sub ShowHere(ByVal isModal As Boolean, OwnerForm As Variant)
    Dim used(0 To USE_TOP) As LongLong
    ShowOn isModal, OwnerForm
    If Not isModal Then Exit Sub
    ' (when it is unloaded, no other thread can show it modally before this loop has ended)
    UseLoop VarPtr(used(0)), ObjPtr(Me)
    Do While mModal
        NextMessage
    Loop
    FormUsed VarPtr(used(0))
End Sub

' Show vbModal of a form that another thread has: that one only shows it, and goes on with its own work. This one waits here until the form is hidden or unloaded.
' False: it is not another one's.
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
    Dim f As Form
    If Not IsMissing(OwnerForm) Then
        If Not OwnerForm Is Nothing Then
            If Not TypeOf OwnerForm Is Form Then RaiseNumber 5
            Set f = OwnerForm
        End If
    End If
    Ready
    If mState = 0 Then FormError 364               ' (Load unloaded it)
    If isModal Then CheckModal
    If isModal And mShown Then FormError 400
    If Not isModal And ModalForm <> 0 And Not mModal Then FormError 401
#If GtkControls Then
    If Not isModal And GtkModal <> 0 And Not mModal Then FormError 401
#End If
    If Not f Is Nothing Then
        f.Ready
        If ParentNow() = MainWindow Then
            mOwner = ObjPtr(f)
            Win32.SetWindowLongPtrW Handle, -8, f.WindowOfTop     ' GWLP_HWNDPARENT
        End If
    End If
    If isModal Then
        StartModal
        ' (the owner cannot be used either, when it is another thread's)
        If Not f Is Nothing Then
            Set f = f.TopForm
            If MemLongLong(ObjPtr(f) + OBJ_HOME) <> HomeNumber Then
                f.Block ObjPtr(Me), True
                ModalStops ObjPtr(Me), ObjPtr(f)
            End If
        End If
    End If
    If mShown Then ComeForward Else ShowNow
End Sub

Friend Function WindowOfTop() As LongLong
    WindowOfTop = TopForm.Handle
End Function

' Prints what is in it, with its controls, and ends the document.
Public Sub PrintForm()
    Dim p As StdPicture
    Ready
    Set p = Looks()
    Printer.Stamp p
    Printer.EndDoc
End Sub

' A picture of all that is in it.
Friend Function Looks() As StdPicture
    Dim r(0 To 3) As Long, b() As Byte, n As LongLong, screenDc As LongLong, dc As LongLong, made As LongLong, bits As LongLong, old As LongLong
    Dim root As LongLong, hide As Boolean, hideChild As Boolean, cloak As Long
    Win32.GetClientRect Handle, VarPtr(r(0))
    n = r(2) * CLngLng(r(3)) * 4
    If n = 0 Then Set Looks = NoPicture(): Exit Function
    ReDim b(0 To n + 53)
    MemInteger(VarPtr(b(0))) = &H4D42                         ' a bitmap file: its header, BITMAPINFOHEADER, the pixels
    MemLong(VarPtr(b(0)) + 2) = n + 54
    MemLong(VarPtr(b(0)) + 10) = 54
    MemLong(VarPtr(b(0)) + 14) = 40
    MemLong(VarPtr(b(0)) + 18) = r(2): MemLong(VarPtr(b(0)) + 22) = r(3)
    MemLong(VarPtr(b(0)) + 26) = &H200001
    screenDc = Win32.GetDC(0)
    dc = Win32.CreateCompatibleDC(screenDc)
    made = Win32.CreateDIBSection(screenDc, VarPtr(b(0)) + 14, 0, VarPtr(bits), 0, 0)
    Win32.ReleaseDC 0, screenDc
    If made = 0 Then Win32.DeleteDC dc: RaiseNumber 7
    old = Win32.SelectObject(dc, made)
    ' Windows draws only what is shown: a hidden form is shown for this moment, cloaked, so that nobody sees it.
    root = Win32.GetAncestor(Handle, 2)                       ' GA_ROOT: the MDI form of a child
    hide = Win32.IsWindowVisible(root) = 0
    If hide Then
        cloak = 1: Win32.DwmSetWindowAttribute root, 13, VarPtr(cloak), 4       ' DWMWA_CLOAK
        Win32.SetWindowPos root, 0, 0, 0, 0, 0, &H457         ' SWP_SHOWWINDOW, NOACTIVATE, NOSENDCHANGING, NOSIZE, NOMOVE, NOZORDER
    End If
    hideChild = Win32.IsWindowVisible(Handle) = 0
    If hideChild Then Win32.SetWindowPos Handle, 1, 0, 0, 0, 0, &H453           ' HWND_BOTTOM
    Win32.PrintWindow Handle, dc, 1                           ' PW_CLIENTONLY
    If hideChild Then Win32.SetWindowPos Handle, 0, 0, 0, 0, 0, &H497           ' SWP_HIDEWINDOW
    If hide Then
        Win32.SetWindowPos root, 0, 0, 0, 0, 0, &H497
        cloak = 0: Win32.DwmSetWindowAttribute root, 13, VarPtr(cloak), 4
    End If
    Win32.GdiFlush
    MemCopy VarPtr(b(0)) + 54, bits, n
    Win32.SelectObject dc, old
    Win32.DeleteDC dc
    Win32.DeleteObject made
    For n = VarPtr(b(0)) + 57 To VarPtr(b(0)) + UBound(b) Step 4: MemByte(n) = 0: Next      ' (no pixel is clear)
    Set Looks = PictureOf(VarPtr(b(0)), UBound(b) + 1, 0, 0, 0)
End Function

' Shows the items of Menu at X, Y (else at the mouse) until the user chooses one or none.
Public Sub PopupMenu(ByVal Menu As Object, Optional Flags As Variant, Optional X As Variant, Optional Y As Variant, Optional DefaultMenu As Variant)
    Dim p(0 To 1) As Long, c As Control, d As Control, f As Long
    Ready
    If Menu Is Nothing Then FormError 427
    If Not TypeOf Menu Is Control Then FormError 427
    Set c = Menu
    If Not IsMissing(Flags) Then f = Flags
    If Not IsMissing(DefaultMenu) Then
        If Not TypeOf DefaultMenu Is Control Then FormError 427
        Set d = DefaultMenu
    End If
    Win32.GetCursorPos VarPtr(p(0))
    Win32.ScreenToClient Handle, VarPtr(p(0))
    If Not IsMissing(X) Then p(0) = ToPixels(Units.TwipsX(CSng(X)))
    If Not IsMissing(Y) Then p(1) = ToPixels(Units.TwipsY(CSng(Y)))
    Win32.ClientToScreen Handle, VarPtr(p(0))
    c.OpenPopup Me, f, p(0), p(1), d
End Sub

Public Sub Hide()
    Ready
    HideNow
End Sub

Public Sub SetFocus()
    Ready
    If Not mShown Or Not IsOn Or Blocked Then RaiseNumber 5
    Win32.SetFocus Handle
#If GtkControls Then
    GtkSys.ComesFront Handle
#End If
End Sub

Public Sub ZOrder(Optional Position As Variant)
    Dim p As Long, n As LongLong
    Ready
    If Not IsMissing(Position) Then p = Position
    If p < 0 Or p > 1 Then RaiseNumber 5
    If p = 0 And mShown Then
        Win32.SetWindowPos Handle, 0, 0, 0, 0, 0, 3               ' SWP_NOSIZE, SWP_NOMOVE: in front it is the active one too
        Exit Sub
    End If
    If p = 1 And Win32.GetActiveWindow() = Handle Then n = FormBehind(Handle)
    Win32.SetWindowPos Handle, p, 0, 0, 0, 0, 19                  ' SWP_NOACTIVATE too
    If n <> 0 Then Win32.SetFocus n                               ' (behind all it is not the active one, unless it is alone)
End Sub

Public Sub Refresh()
    Ready
    Spoil 0, True
    UpdateNow
End Sub

' Validate of the control with the focus: error 380 when it says no.
Public Sub ValidateControls()
    Dim c As Control
    Ready
    Set c = ControlAt(mFocused)
    If c Is Nothing Then Exit Sub
    If Not c.RaiseValidate() Then RaiseNumber 380
End Sub
