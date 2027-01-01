Attribute VB_Name = "FormData"
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "DataLook"
' What forms and controls share (compiler/DESIGN.md "Forms"): the windows and their messages, the message loop, the keys that move the
' focus, and the events of focus and activation. Only std-lib sees these names.
Option Explicit

Private MARK As String                    ' the property of a window that holds the address of its object. (An ActiveX control in this process may
                                          ' be made with UBE too, and has windows with objects of its own; and the program may run twice, with its
                                          ' code at the same place in both: the name says whose they are)
Public Const FORM_CLASS As String = "UBE.Form"
Public Const PLAIN_CLASS As String = "UBE.FormNoDC"     ' HasDC False
Private Const MAIN_CLASS As String = "UBE.Main"
Private Const RING As Long = 32775        ' WM_APP + 7, to the hidden window
Private Const CLOSES As Long = 32772      ' and this: this thread's forms are to be unloaded (CloseAsked)
Private Const POINTED As Long = 32776     ' and this: Screen.MousePointer was changed by another thread

Public PerFormThread GuiThread As Long                  ' the thread that has the forms, 0 before the first one
Private PerFormThread mClosing As LongPtr               ' the one of a thread that no longer has the forms
Public PerFormThread MainWindow As LongLong             ' the hidden window that owns every form without an owner
Public PerFormThread Loaded As Collection               ' the loaded forms, in the order of loading
Public PerFormThread ModalForm As LongLong              ' the newest form shown modally, or 0 (an address, as those below)
Public FontTurn As Long                  ' counts the changes of the system's fonts
Public ScreenPointer As Long             ' Screen.MousePointer
Public ScreenIcon As StdPicture          ' and its MouseIcon. Where there are several threads: read with ScreenIconNow, changed with PutScreenIcon
Private mIconGate As LongLong
Public PerFormThread PopupForm As LongLong              ' the form whose menu PopupMenu shows now
Public PerFormThread Dragging As Boolean                ' a control is being dragged (Drags.bas)
Public DragProc As LongLong               ' Drags.DragMessage, from the first DragMode or Drag on
Public OleProc As LongLong                ' OleDrag.OleMessage, from the first use of OLE drag and drop on
Public PerFormThread DragCount As Long                  ' how many times OLE drag and drop took the mouse
Public PerFormThread MenuKeyOver As Boolean             ' Shift+F10 asked for a menu, and the program wants none: letting F10 go does not open the menu bar
Public SeeThroughs As Boolean             ' there is a UserControl with BackStyle 0
Public DownloadProc As LongLong           ' Downloads.DownloadsHere, from the first AsyncRead on
Public ControlProc As LongLong            ' Components.ControlMessage, from the first UserControl on
Public CarryProc As LongLong              ' Carriers.CarryFocus, from the first ActiveX control on that others have
Public PerFormThread Carried As Long                    ' how many of those there are
Public PerThread Bares As Long            ' how many of those have no window in their container (Carrier.GoPlace)
Public PerThread Shapeds As Long          ' how many of those have a window of the shape of what is drawn (Carrier.Reshape)
Public PerThread BareFocus As LongLong    ' the window in such a one that has the focus, while the container has it for the control
Public BindProc As LongLong               ' Feeds.BindTell, from the first control on that shows a field of a record
Public NoteProc As LongLong               ' HostBinds.NoteEnd, from the first ActiveX control on that shows a field
Public LinkProc As LongLong               ' Links.LinkTell, from the first DDE link on
Public DataProc As LongLong               ' Feeds.DataTell, from the first Data control on
Public HostProc As LongLong               ' Hosts.HostKey, from the first ActiveX control on a form on
Public PerFormThread MenuFrame As LongLong              ' the form that has menus of the object of an OLE container now, and
Public MenuProc As LongLong               ' OleBox.GuestMenu, which looks for messages that are for those, and
Public PerFormThread MenuResult As LongLong             ' what it answers
Public BoxProc As LongLong                ' OleBox.BoxKey, from the first OLE container on that has had an object
Public PerFormThread AccessNow As Long                  ' the letter of Control.AccessPressed
Private PerFormThread mPath() As LongLong               ' the UserControls that mFocus is in (VBControlExtender), the outermost first
Private PerFormThread mPathCount As Long
Private mDpi As Long
Private PerFormThread mThread As Long     ' this thread, once it waited or rang
Private mStartLock As LongLong            ' where each thread has its own forms (ProjectHomes): of MARK,
Private mAsking As Long                   ' 1: the forms are asked whether the program may end (CloseAsked),
Private mAskedAt As Long                  ' and when that was over the last time, as Windows' messages tell the time
Private mAllGate As LongLong              ' of the loaded forms of all threads, in the order of loading, and how many there are
Private mAllForms() As LongLong
Private mAllCount As Long
Private mFront As LongLong                ' the one of them that has the focus, or had it last
Private PerFormThread mActive As LongLong               ' the form that had Activate last: an MDI form for its children too
Private PerFormThread mActiveChild As LongLong          ' the MDI child that had Activate last; it stays that while another window is active
Private PerFormThread mFocus As LongLong                ' the form or control that had GotFocus last
Private PerFormThread mFocusForm As LongLong            ' the form that has the focus now, or had it last; its events may still be to come (Screen.ActiveForm)
Private PerFormThread mMoves() As LongLong              ' windows that got the focus since, oldest first: their events are to come
Private PerFormThread mMoveCount As Long
Private PerFormThread mTakenKey As Long                 ' a key that went down for the form alone: its KeyUp is nobody's
Private PerFormThread mHover As LongLong                ' MouseHover: the form or control that the mouse is on, or 0
Private PerFormThread mHoverWaits As Boolean            ' its resting is still to come; else it rested at this place of the window
Private PerFormThread mHoverX As Long
Private PerFormThread mHoverY As Long
Public PerFormThread ByMessage As Boolean               ' a message is handled that is for no window of these: ADO's to its events (Feeds.FeInvoke)
Private PerFormThread mLate As LongLong                 ' RINGs wait since then (SysMilliseconds): RingCame
Private PerFormThread mRingAt As LongLong               ' the last one came then
Private PerFormThread mRingsFrom As LongLong            ' and one after the other since then
Private PerFormThread mUnpainted() As LongLong           ' windows whose Paint event waits until this thread has no lock (DOOR_PAINT)
Private PerFormThread mUnpaintedCount As Long
Private PerFormThread mRung As Long                     ' 1: it rang while there was no hidden window (FormDoor)

' ---------------------------------------------------------------- the start

' The first form is about to be made. Error 5 on another thread than the one that has the forms.
Public Sub GuiStart()
    Dim t As Long, was As LongLong
    t = Win32.GetCurrentThreadId()
    If GuiThread = t Then Exit Sub
    If ProjectCarried Then
        CarryClaim AddressOf FormDoor
    End If
    ' (a component can show its forms on another thread once none is loaded)
    If GuiThread <> 0 Then If ServeObjects = 0 And ServeApart = 0 Then RaiseNumber 5 Else If GuiStop(0, 0) = 2 Then RaiseNumber 5
    GuiThread = t
    If ProjectHomes Then
        SysLockEnter mStartLock
        If MARK = "" Then MARK = "UBE" & Hex$(SysInstance()) & "." & Hex$(SysProcessId())
        SysLockLeave mStartLock
    Else
        MARK = "UBE" & Hex$(SysInstance()) & "." & Hex$(SysProcessId())
    End If
    If Loaded Is Nothing Then Set Loaded = New Collection
    ReDim mMoves(0 To 15): ReDim mPath(0 To 7)
    MakeClass FORM_CLASS, 40, 32512       ' CS_DBLCLKS, CS_OWNDC
    MakeClass PLAIN_CLASS, 8, 32512
    MakeClass MAIN_CLASS, 0, 32512
    If ProjectCarried Then
        ' (whoever rings looks at the window after it has written mRung, and this writes the window before it looks at that: one of them sees the other)
        was = AtomicExchange(MainWindow, Win32.CreateWindowExW(0, StrPtr(MAIN_CLASS), StrPtr(AppTitle()), &H80000000, 0, 0, 0, 0, 0, 0, SysInstance(), 0))
    Else
        MainWindow = Win32.CreateWindowExW(0, StrPtr(MAIN_CLASS), StrPtr(AppTitle()), &H80000000, 0, 0, 0, 0, 0, 0, SysInstance(), 0)
    End If
    FormLoop = AddressOf FormsRun
    GuiAtEnd = AddressOf GuiStop
    FormMessage = AddressOf MessageTaken
    ' (a ring that did not see the window yet)
    If ProjectCarried Then If AtomicAdd(mRung, 0) <> 0 Then Win32.PostMessageW MainWindow, RING, 0, 0
End Sub

' The forms' hidden window goes, unless one is loaded (2). 1: it belongs to another thread, which was told.
Public Function GuiStop(ByVal A As LongLong, ByVal B As LongLong) As Long
    If mClosing <> 0 Then If Win32.IsWindow(mClosing) = 0 Then mClosing = 0
    If mClosing <> 0 Then GuiStop = 1
    If GuiThread = 0 Then Exit Function
    If ProjectHomes Then
        ' (at the thread's end its list is gone already)
        If Not NoForms() Or Carried > 0 Then GuiStop = 2: Exit Function
    Else
#If GtkControls Then
        If Not NoForms() Then GuiStop = 2: Exit Function
#End If
        If Loaded.Count > 0 Or Carried > 0 Then GuiStop = 2: Exit Function
    End If
#If GtkControls Then
    HomeEnds
#End If
    mLate = 0                             ' (its timer goes with the window, whose last messages come to CountedProc)
    If Win32.IsWindow(MainWindow) <> 0 Then
        If GuiThread = Win32.GetCurrentThreadId() Then
            Win32.DestroyWindow MainWindow
        Else
            mClosing = MainWindow
            GuiStop = 1
            Win32.PostMessageW MainWindow, 16, 0, 0           ' WM_CLOSE
        End If
    End If
    TipGone
    MainWindow = 0
    GuiThread = 0
End Function

' The door of these windows, where other threads' uses of them come in (Carry). RING is a message to the hidden window. That is made by the first form
' (GuiStart); before it mRung rings, so Printer and Screen need no window, and on Linux Printer needs no X server.
Public Function FormDoor(ByVal What As Long, ByVal Milliseconds As Long) As Long
    Dim msg(0 To 5) As LongLong, k As Long, at As LongLong, opened As Long
    If ProjectHomes Then If mThread = 0 Then mThread = SysThreadId()
#If LockCheck Then
    If What <> DOOR_RING And What <> DOOR_POINT And What <> DOOR_CLOSE Then LockFree StrPtr("a door")
#End If
    If MainWindow = 0 Then
        If What = DOOR_WAIT Or What = DOOR_NEXT Then
            ' (calls of COM for this thread's objects come as messages)
            If CrossProc <> 0 Then If (MemLong(ThreadBlock + TB_COM) And 1) <> 0 Then GuiStart: Exit Function
            SysWaitWhile VarPtr(mRung), 0, Milliseconds
            opened = CarryOpen
            If What = DOOR_NEXT Then CarryOpen = 1
            If AtomicExchange(mRung, 0) <> 0 Then CarryServe
            CarryOpen = opened
            Exit Function
        End If
    End If
    Select Case What
    Case DOOR_OPEN
        If Loaded Is Nothing Then Set Loaded = New Collection
        FormMessage = AddressOf MessageTaken
    Case DOOR_FIRST: FormDoor = FirstOf()
    Case DOOR_LOOSE: FormDoor = IsLoose()
    Case DOOR_PAINT
        Do While mUnpaintedCount > 0
            mUnpaintedCount = mUnpaintedCount - 1
            Win32.RedrawWindow mUnpainted(mUnpaintedCount), 0, 0, 5            ' RDW_INVALIDATE, RDW_ERASE
        Loop
#If GtkControls Then
        GtkPaintLate
#End If
    Case DOOR_POINT, DOOR_CLOSE
        at = RingBlock - ThreadBlock
        If MemLongLong(VarPtr(MainWindow) + at) <> 0 Then Win32.PostMessageW MemLongLong(VarPtr(MainWindow) + at), IIf(What = DOOR_POINT, POINTED, CLOSES), 0, 0
    Case DOOR_RING
        ' (another thread's: its variables are in its block)
        at = RingBlock - ThreadBlock
        k = AtomicExchange(MemLong(VarPtr(mRung) + at), 1)
        If MemLongLong(VarPtr(MainWindow) + at) <> 0 Then
            Win32.PostMessageW MemLongLong(VarPtr(MainWindow) + at), RING, 0, 0
        Else
            SysWakeAll VarPtr(mRung) + at
            If WakeThread <> 0 Then k = ComCall(WakeThread, -1, MemLong(VarPtr(mThread) + at))
        End If
    Case DOOR_WAIT
#If GtkControls Then
        GtkDrawNow
#End If
        ' (the ring last: what comes after it was looked for ends the wait)
        If CrossProc <> 0 Then If ComCall(CrossProc, -1, CROSS_WAIT, 0, 0, 0) <> 0 Then Exit Function
        If Win32.PeekMessageW(VarPtr(msg(0)), 0, 15, 15, 1) <> 0 Then            ' WM_PAINT
            If MemLong(VarPtr(msg(1))) = 18 Then                                 ' (WM_QUIT comes whatever is asked for: it is for the program's loop)
                Win32.PostQuitMessage MemLong(VarPtr(msg(2)))
                SysWaitWhile VarPtr(msg(1)), 18, 10
            Else
                Win32.DispatchMessageW VarPtr(msg(0))
            End If
        ElseIf Win32.PeekMessageW(VarPtr(msg(0)), MainWindow, RING, POINTED, 1) <> 0 Then
#If GtkControls Then
            If MemLong(VarPtr(msg(1))) = POINTED Then GtkPointers
#End If
            If MemLong(VarPtr(msg(1))) = POINTED Then ShowPointer
        Else
            If Milliseconds < 0 Or Milliseconds > 1000 Then Milliseconds = 1000
            Win32.MsgWaitForMultipleObjects 0, 0, 0, Milliseconds, &H68          ' QS_POSTMESSAGE, QS_PAINT, QS_SENDMESSAGE
        End If
    Case DOOR_NEXT
        If Win32.PeekMessageW(VarPtr(msg(0)), 0, 0, 0, 1) <> 0 Then
            MessageTaken 0, VarPtr(msg(0))
        Else
#If DebugBuild Then
            If DebugIdle() Then Exit Function
#End If
            Win32.MsgWaitForMultipleObjects 0, 0, 0, Milliseconds, &H4FF         ' QS_ALLINPUT
        End If
    End Select
End Function

' This window is drawn without the program's Paint event, which waits for a lock (Carry.PaintWaits): its time comes with DOOR_PAINT.
Public Function PaintLater(ByVal hWnd As LongLong) As Boolean
    Dim i As Long
    If Not PaintWaits() Then Exit Function
    PaintLater = True
    For i = 0 To mUnpaintedCount - 1
        If mUnpainted(i) = hWnd Then Exit Function
    Next
    If mUnpaintedCount = 0 Then ReDim mUnpainted(0 To 7) Else If mUnpaintedCount > UBound(mUnpainted) Then ReDim Preserve mUnpainted(0 To 2 * mUnpaintedCount)
    mUnpainted(mUnpaintedCount) = hWnd
    mUnpaintedCount = mUnpaintedCount + 1
End Function

Private Function FirstOf() As Long
    Dim f As Form, c As ChildForm
#If GtkControls Then
    If GtkIs(DoorObject) Then DoorObject = 0: Exit Function
#End If
    Set f = FormObject(DoorObject)
    DoorObject = 0
    If Not TypeOf f Is ChildForm Then Exit Function
    Set c = f
    On Error GoTo failed
    DoorObject = c.FrameReady()
    Exit Function
failed:
    DoorNumber = Err.Number: DoorSource = Err.Source: DoorText = Err.Description
    FirstOf = 1
End Function

' (A printer is a thread's for one member only.)
Private Function IsLoose() As Long
    Dim v As Visual, f As Form, o As Object
    MemLongLong(VarPtr(o)) = DoorObject
    ObjAddRef DoorObject
    ' (Control first: any other class could be one of the UserControl in it, which would be made for the answer)
    If TypeOf o Is Control Then
    ElseIf TypeOf o Is Form Then
        Set f = o
        If Not f.IsLoaded Then If IsRoot(ObjPtr(f)) Then IsLoose = 1
    ElseIf TypeOf o Is Visual Then
        IsLoose = 1
#If GtkControls Then
    ElseIf TypeOf o Is GtkForm Then
        If Not GtkFormAt(DoorObject).IsLoaded Then IsLoose = 1
#End If
    End If
End Function

' What a window without an icon of its own shows: the program's icon, else the system's.
Public Function ProgramIcon() As LongLong
    ProgramIcon = Win32.LoadIconW(SysInstance(), 1)
    If ProgramIcon = 0 Then ProgramIcon = Win32.LoadIconW(0, 32512)
End Function

Private Sub MakeClass(ByVal Name As String, ByVal Style As Long, ByVal Cursor As LongLong)
    Dim wc(0 To 9) As LongLong            ' WNDCLASSEXW
    MemLong(VarPtr(wc(0))) = 80
    MemLong(VarPtr(wc(0)) + 4) = Style
    If ProjectCarried Then wc(1) = AddressOf CountedProc Else wc(1) = AddressOf WindowProc
    wc(3) = SysInstance()
    wc(4) = ProgramIcon()
    wc(5) = Win32.LoadCursorW(0, Cursor)
    wc(8) = StrPtr(Name)
    If ProjectHomes Then
        ' (Windows makes a class's small icon when a window first needs it, one too many when two threads show their first at once, and never frees that: so it gets a shared one)
        wc(9) = Win32.LoadImageW(SysInstance(), 1, 1, Win32.GetSystemMetrics(49), Win32.GetSystemMetrics(50), &H8000&)
        If wc(9) = 0 Then wc(9) = Win32.LoadImageW(0, 32512, 1, Win32.GetSystemMetrics(49), Win32.GetSystemMetrics(50), &H8000&)
    End If
    Win32.RegisterClassExW VarPtr(wc(0))
End Sub

Public Function ScreenDpi() As Long
    Dim dc As LongLong
    If mDpi = 0 Then
        Win32.SetProcessDPIAware
        dc = Win32.GetDC(0)
        mDpi = Win32.GetDeviceCaps(dc, 88)          ' LOGPIXELSX
        Win32.ReleaseDC 0, dc
        If mDpi = 0 Then mDpi = 96
    End If
    ScreenDpi = mDpi
End Function

' A form of the library's own, with today's look: Windows' own font for its texts, and labels as high as that needs.
Public Sub StyleFonts(ByVal F As Form)
    Dim c As Control
    If ProjectStyled = 0 Then Exit Sub
    If Not StylesOn(0) Then Exit Sub
    F.Ready
    F.OwnFont.Name = "Segoe UI": F.OwnFont.Size = 9
    For Each c In F.Items
        c.OwnFont.Name = "Segoe UI": c.OwnFont.Size = 9
        If TypeOf c Is Label Then If c.TwipsHeight < 240 Then c.PutSize c.TwipsLeft, c.TwipsTop - 30, c.TwipsWidth, 240
    Next
End Sub

' The primary screen's width (0) or height (1) in twips.
Public Function ScreenSize(ByVal Which As Long) As Double
    Dim dpi As Long
    dpi = ScreenDpi()                     ' (first: it makes Windows tell the true size)
    ScreenSize = Win32.GetSystemMetrics(Which) * 1440# / dpi
End Function

' The form that has the focus, or had it last, if it is still loaded: an MDI child, or the MDI form when a control of its own has it.
Public Function FormWithFocus() As Form
    Dim i As Long
    If ProjectLanes Then
        Set FormWithFocus = FormObject(mFocusForm)
    ElseIf ProjectCarried Then
        SysLockEnter mAllGate
        For i = 0 To mAllCount - 1
            If mAllForms(i) = mFront Then Set FormWithFocus = FormObject(mFront): Exit For
        Next
        SysLockLeave mAllGate
    Else
        Set FormWithFocus = FormObject(mFocusForm)
    End If
End Function

' Twips to the nearest pixel, and back.
Public Function ToPixels(ByVal Twips As Double) As Long
    Dim p As Double
    p = Int(Twips * ScreenDpi() / 1440 + 0.5)
    If p > 32767 Then p = 32767
    If p < -32768 Then p = -32768
    ToPixels = p
End Function

' A width or height in twips: one that is negative in whole twips is refused. And one that Move or Size gets: there any negative one is.
Public Function SizeToPixels(ByVal Twips As Double) As Long
    If Twips < -0.5 Then RaiseNumber 380
    SizeToPixels = ToPixels(Twips)
End Function

Public Function MoveSize(Size As Variant) As Single
    MoveSize = CSng(Size)
    If MoveSize < 0 Then RaiseNumber 5
End Function

Public Function ToTwips(ByVal Pixels As Long) As Double
    ToTwips = Pixels * 1440# / ScreenDpi()
End Function

' A color as a property takes it: 380 for one that is none.
Public Sub CheckColor(ByVal Color As Long)
    Dim top As Long
    top = (Color And &HFF000000^) \ &H1000000
    If top = 0 Or top = 1 Or top = 2 Then Exit Sub
    If top = 128 And (Color And &HFFFFFF) <= 24 Then Exit Sub
    RaiseNumber 380
End Sub

' The same as red, green and blue.
Public Function RealColor(ByVal Color As Long) As Long
    If (Color And &HFF000000) = &H80000000 Then RealColor = Win32.GetSysColor(Color And 255) Else RealColor = Color And &HFFFFFF
End Function

' What is given for an icon: an empty picture for Nothing, error 380 for another kind.
Public Function IconOrNone(ByVal Icon As StdPicture) As StdPicture
    If Icon Is Nothing Then Set IconOrNone = NoPicture(): Exit Function
    If Icon.Type > 0 And Icon.Type <> vbPicTypeIcon Then RaiseNumber 380
    Set IconOrNone = Icon
End Function

' The errors that only forms and controls give, with their texts.
' The text that shows the value of a field: none for no value, and for bytes.
Public Function TextOfField(ByVal Value As Variant) As String
    If Not (IsNull(Value) Or IsArray(Value)) Then TextOfField = CStr(Value)
End Function

Public Sub FormError(ByVal Number As Long, Optional ByVal Name As String)
    Dim s As String
    Select Case Number
    Case 398: s = "Client Site not available"
    Case 340: s = "Control array element '" & Name & "' doesn't exist"
    Case 341: s = "Invalid control array index"
    Case 343: s = "Object not an array"
    Case 360: s = "Object already loaded"
    Case 362: s = "Can't unload controls created at design time"
    Case 721: s = "'" & Name & "' is not a valid control container"
    Case 720: s = "'" & Name & "' is not a valid control type"
    Case 726: s = "Control '" & Name & "' does not have the align property, so it cannot be placed directly on the MDI form"
    Case 727: s = "There is already a control with the name '" & Name & "'"
    Case 728: s = "'" & Name & "' is not a legal control name"
    Case 729: s = "Controls.Remove can only remove controls added with Controls.Add"
    Case 361: s = "Can't load or unload this object"
    Case 364: s = "Object was unloaded"
    Case 365: s = "Unable to unload within this context"
    Case 366: s = "No MDI Form available to load"
    Case 383: s = "'" & Name & "' property is read-only"
    Case 384: s = "A form can't be moved or sized while minimized or maximized"
    Case 400: s = "Form already displayed; can't show modally"
    Case 401: s = "Can't show non-modal form when modal form is displayed"
    Case 387: s = "'" & Name & "' property can't be set on this control"
    Case 395: s = "Cannot use separator bar as menu name for this control"
    Case 403: s = "MDI forms cannot be shown modally"
    Case 404: s = "MDI child forms cannot be shown modally"
    Case 425: s = "Invalid object use"
    Case 427: s = "Invalid object type; Menu control required"
    Case 428: s = "Popup menu must have at least one submenu"
    Case 460: s = "Invalid Clipboard format"
    Case 461: s = "Specified format doesn't match format of data"
    Case 396: s = "'" & Name & "' property cannot be set within a page"
    Case 482: s = "Printer error"
    Case 484: s = "Problem getting printer information from the system. Make sure the printer is set up correctly."
    Case 521: s = "Can't open Clipboard"
    Case 673: s = "Expected at least one argument."
    Case 675: s = "Non-intrinsic OLE drag and drop formats used with SetData require Byte array data.  GetData may return more bytes than were given to SetData."
    Case 676: s = "Requested data was not supplied to the DataObject during the OLESetData event."
    Case 480: s = "Can't create AutoRedraw image"
    Case 481: s = "Invalid picture"
    Case 730: s = "Control '" & Name & "' not found"
    Case 391: s = "Windowless UserControls only support BorderStyle = None"
    Case 724: s = "Can't have windowed child controls on a windowless control."
    End Select
    Err.Raise Number, , s
End Sub

' ---------------------------------------------------------------- objects and their windows

Public Sub MarkWindow(ByVal hWnd As LongLong, ByVal Address As LongLong)
    Win32.SetPropW hWnd, StrPtr(MARK), Address
End Sub

Public Function VisualOf(ByVal hWnd As LongLong) As Visual
    If ProjectCarried Then If SysWindowElsewhere(hWnd) Then Exit Function         ' (only what this thread may use as it is)
    Set VisualOf = VisualAt(Win32.GetPropW(hWnd, StrPtr(MARK)))
End Function

' The form or control at an address, or Nothing for 0.
Public Function VisualAt(ByVal Address As LongLong) As Visual
    Dim v As Visual
    If Address = 0 Then Exit Function
    MemLongLong(VarPtr(v)) = Address      ' borrowed
    Set VisualAt = v
    MemLongLong(VarPtr(v)) = 0
End Function

Public Function FormObject(ByVal Address As LongLong) As Form
    Dim f As Form
    If Address = 0 Then Exit Function
    MemLongLong(VarPtr(f)) = Address
    Set FormObject = f
    MemLongLong(VarPtr(f)) = 0
End Function

Public Function ControlAt(ByVal Address As LongLong) As Control
    Dim c As Control
    If Address = 0 Then Exit Function
    MemLongLong(VarPtr(c)) = Address
    Set ControlAt = c
    MemLongLong(VarPtr(c)) = 0
End Function

' The form of the program in front of all but Window that can be the active one, 0 for none. (On Linux the window manager may have brought Window forward
' without a word: it need not be the first here.)
Public Function FormBehind(ByVal Window As LongLong) As LongLong
    Dim h As LongLong, f As Form
    h = Win32.GetWindow(Window, 0)                                ' GW_HWNDFIRST
    Do Until h = 0
        For Each f In Loaded
            If f.Handle = h And h <> Window Then If Win32.IsWindowVisible(h) <> 0 And Win32.IsWindowEnabled(h) <> 0 Then FormBehind = h: Exit Function
        Next
        h = Win32.GetWindow(h, 2)                                 ' GW_HWNDNEXT
    Loop
End Function

' ---- an ActiveX control without a window: its own windows are never shown, and what they do is done in the container's

' What such a control is asked (Carrier.Bare).
Public Enum BareAsks
    BareWant = 1                          ' the window H is to have the focus
    BareSpoil                             ' its area at P (0: all) is to be painted again,
    BareNow                               ' at once
    BareHold                              ' it wants all of the mouse (P 1), or no more
    BareFetch                             ' its pixels, as they are in the container, into the Shadow at P
    BarePut                               ' and back
    BareTip                               ' the container's window, for a tip, and the place there: P: the window H, the place in that
End Enum

' The form of the control that V stands on, when that has no window; else Nothing.
Public Function BareFormOf(ByVal V As Visual) As Form
    Dim f As Form
    If Bares = 0 Then Exit Function
    Set f = V.FormOf()
    If f Is Nothing Then Exit Function
    Set f = f.RealForm()
    If f.IsBare Then Set BareFormOf = f
End Function

' The same for one with BackStyle 0 whose window has the shape of what is drawn, when V is drawn in that.
Public Function ShapedFormOf(ByVal V As Visual) As Form
    Dim f As Form
    If Shapeds = 0 Then Exit Function
    Set f = V.FormOf()
    If f Is Nothing Then Exit Function
    Set f = f.RealForm()
    If f.ShapeHas(V.Ground) Then Set ShapedFormOf = f
End Function

' What stands on V was moved, shown or hidden.
Public Sub ShapeStale(ByVal V As Visual)
    Dim f As Form
    Set f = ShapedFormOf(V)
    If Not f Is Nothing Then f.Reshape False
End Sub

' The region of the rectangles number First to Last at At (4 Longs each), moved by X, Y.
Public Function ShapeRegion(ByVal At As LongLong, ByVal First As Long, ByVal Last As Long, ByVal X As Long, ByVal Y As Long) As LongLong
    Dim other As LongLong, p As LongLong
    If First > Last Then ShapeRegion = Win32.CreateRectRgn(0, 0, 0, 0): Exit Function
    If First = Last Then
        p = At + First * 16^
        ShapeRegion = Win32.CreateRectRgn(MemLong(p) + X, MemLong(p + 4) + Y, MemLong(p + 8) + X, MemLong(p + 12) + Y)
        Exit Function
    End If
    ShapeRegion = ShapeRegion(At, First, (First + Last) \ 2, X, Y)
    other = ShapeRegion(At, (First + Last) \ 2 + 1, Last, X, Y)
    Win32.CombineRgn ShapeRegion, ShapeRegion, other, 2                      ' RGN_OR
    Win32.DeleteObject other
End Function

' The window H gets the shape of the N rectangles at At (N below 0: all of it again). Was is the region that it had before, as this kept it (0: all);
' what it does not cover any more is painted by what is behind it.
Public Sub ShapeWindow(ByVal H As LongLong, ByVal N As Long, ByVal At As LongLong, ByRef Was As LongLong)
    Dim r(0 To 3) As Long, p(0 To 1) As Long, all As LongLong, old As LongLong
    Win32.GetWindowRect H, VarPtr(r(0))
    p(0) = r(0): p(1) = r(1)
    Win32.ScreenToClient Win32.GetParent(H), VarPtr(p(0))
    all = Win32.CreateRectRgn(p(0), p(1), p(0) + r(2) - r(0), p(1) + r(3) - r(1))
    old = Was
    If old = 0 Then old = all
    If N < 0 Then
        Was = 0
        Win32.SetWindowRgn H, 0, 1
    Else
        Was = ShapeRegion(At, 0, N - 1, p(0), p(1))
        Win32.SetWindowRgn H, ShapeRegion(At, 0, N - 1, 0, 0), 0             ' (the system has that now)
        Win32.CombineRgn old, old, Was, 4                                   ' RGN_DIFF
        Win32.RedrawWindow Win32.GetParent(H), 0, old, 133                  ' RDW_INVALIDATE, RDW_ERASE, RDW_ALLCHILDREN
    End If
    If old <> all Then Win32.DeleteObject old
    Win32.DeleteObject all
End Sub

Public Sub GiveFocus(ByVal hWnd As LongLong)
    Dim v As Visual, f As Form
    If [@Handled]("@CARRY", "") Then
        If Bares > 0 Then
            Set v = VisualOf(hWnd)
            If Not v Is Nothing Then Set f = BareFormOf(v)
            If Not f Is Nothing Then f.Bare BareWant, hWnd, 0: Exit Sub
        End If
    End If
    Win32.SetFocus hWnd
#If GtkControls Then
    GtkSys.ComesFront hWnd
#End If
End Sub

Public Function FocusNow() As LongLong
    If BareFocus <> 0 Then FocusNow = BareFocus Else FocusNow = Win32.GetFocus()
End Function

' The window H shows what is behind it: the area at R (0: all) of what it stands on is painted first.
Public Sub SpoilBehind(ByVal H As LongLong, ByVal R As LongLong, ByVal Box As Visual)
    Dim p(0 To 3) As Long, k As Long
    If Win32.IsWindowVisible(H) = 0 Then Exit Sub
    If R = 0 Then Win32.GetClientRect H, VarPtr(p(0)) Else MemCopy VarPtr(p(0)), R, 16
    For k = 0 To 2 Step 2
        Win32.ClientToScreen H, VarPtr(p(k))
        Win32.ScreenToClient Box.Ground, VarPtr(p(k))
    Next
    Box.Spoil VarPtr(p(0)), True, True
End Sub

' Whether V, which shows what is behind it, takes the mouse at the place L of the screen. (What is in front of it was asked before and did not.)
Public Function TakesHit(ByVal V As Visual, ByVal L As LongLong, ByVal Box As Visual) As Boolean
    Dim p(0 To 1) As Long, q(0 To 1) As Long, r(0 To 3) As Long, mine As Long, h As LongLong, o As Visual
    p(0) = PlaceIn(L, 0): p(1) = PlaceIn(L, 16)
    q(0) = p(0): q(1) = p(1)
    Win32.ScreenToClient V.Handle, VarPtr(q(0))
    mine = V.HitAt(q(0), q(1))
    If mine >= 3 Or mine <= 0 Or V.Handle = 0 Then TakesHit = (mine >= 3): Exit Function
    ' (near it, or on something that lets through: something behind it may want it more)
    h = V.Handle
    Do
        h = Win32.GetWindow(h, 2)                                 ' GW_HWNDNEXT
        If h = 0 Then Exit Do
        If Win32.IsWindowVisible(h) <> 0 Then
            Win32.GetWindowRect h, VarPtr(r(0))
            If p(0) >= r(0) And p(0) < r(2) And p(1) >= r(1) And p(1) < r(3) Then
                Set o = VisualOf(h)
                If o Is Nothing Then Exit Function
                If Not o.SeesThrough Then Exit Function
                q(0) = p(0): q(1) = p(1)
                Win32.ScreenToClient h, VarPtr(q(0))
                If o.HitAt(q(0), q(1)) > mine Then Exit Function
            End If
        End If
    Loop
    q(0) = p(0): q(1) = p(1)
    Win32.ScreenToClient Box.Ground, VarPtr(q(0))
    TakesHit = Box.BoxUnder(q(0), q(1)) Is Nothing
End Function

' Before V, a UserControl with BackStyle 0, is painted: what lies under it.
Public Sub PaintUnder(ByVal V As Visual)
    Dim h As LongLong, r(0 To 3) As Long, q(0 To 3) As Long
    Win32.GetWindowRect V.Handle, VarPtr(r(0))
    h = V.Handle
    Do
        h = Win32.GetWindow(h, 2)                                 ' GW_HWNDNEXT
        If h = 0 Then Exit Do
        If Win32.IsWindowVisible(h) <> 0 Then
            Win32.GetWindowRect h, VarPtr(q(0))
            If q(0) < r(2) And q(2) > r(0) And q(1) < r(3) And q(3) > r(1) Then
                ' (Windows' UpdateWindow does nothing for such a window while there are others to paint)
                If (Win32.GetWindowLongPtrW(h, -20) And 32) = 0 Then
                    Win32.UpdateWindow h
                ElseIf Win32.GetUpdateRect(h, 0, 0) <> 0 Then
                    Win32.SendMessageW h, 15, 0, 0                ' WM_PAINT
                End If
            End If
        End If
    Loop
End Sub

' The window Upper is in the window Lower, or in front of it where both are in the same one.
Private Function IsOver(ByVal Upper As LongLong, ByVal Lower As LongLong) As Boolean
    Dim a As LongLong, x As LongLong, up As LongLong
    If Upper = Lower Or Win32.IsChild(Upper, Lower) <> 0 Then Exit Function
    a = Lower
    Do While a <> 0
        If Win32.IsChild(a, Upper) <> 0 Then
            If a = Lower Then IsOver = True: Exit Function
            Exit Do
        End If
        x = a                                                     ' (what holds Lower, in the window that holds both)
        a = Win32.GetParent(a)
    Loop
    up = x
    Do
        up = Win32.GetWindow(up, 3)                               ' GW_HWNDPREV
        If up = 0 Then Exit Function
        If up = Upper Then IsOver = True: Exit Function
        If Win32.IsChild(up, Upper) <> 0 Then IsOver = True: Exit Function
    Loop
End Function

' The area R of V was painted: the UserControls that it shows through and that lie over it come after it.
Public Sub PaintOver(ByVal V As Visual, R() As Long)
    Dim f As Form, c As Control
    If V.Handle = 0 Then Exit Sub
    Set f = V.FormOf()
    Do Until f Is Nothing                                         ' (from a UserControl on to what it stands on)
        PaintThose f, V.Ground, R
        Set c = f.Host()
        If c Is Nothing Then Exit Do
        Set f = FormObject(c.FormAddress)
    Loop
End Sub

Private Sub PaintThose(ByVal F As Form, ByVal H As LongLong, R() As Long)
    Dim c As Control, p(0 To 3) As Long, q(0 To 3) As Long, k As Long
    For Each c In F.Items
        If c.SeesThrough And c.Handle <> 0 And c.Handle <> h Then
            If Win32.IsWindowVisible(c.Handle) = 0 Then
            ElseIf IsOver(c.Handle, h) Then
                For k = 0 To 3: p(k) = R(k): Next
                For k = 0 To 2 Step 2
                    Win32.ClientToScreen h, VarPtr(p(k))
                    Win32.ScreenToClient c.Handle, VarPtr(p(k))
                Next
                Win32.GetClientRect c.Handle, VarPtr(q(0))
                If p(0) < 0 Then p(0) = 0
                If p(1) < 0 Then p(1) = 0
                If p(2) > q(2) Then p(2) = q(2)
                If p(3) > q(3) Then p(3) = q(3)
                If p(0) < p(2) And p(1) < p(3) Then Win32.RedrawWindow c.Handle, VarPtr(p(0)), 0, 133      ' (with the windows in it)
            End If
        End If
    Next
End Sub

' ---------------------------------------------------------------- control arrays

' The control array Name of a form: Table and Offset are where its events go (compiler/ClassGen.cls).
Public Function NewArray(ByVal Owner As Form, ByVal Name As String, ByVal Table As LongLong, ByVal Offset As LongLong) As ControlArray
    Dim a As ControlArray
    Set a = New ControlArray
    a.Start ObjPtr(Owner), Name, Table, Offset
    Owner.AddArray a
    Set NewArray = a
End Function

' The form of an element and its Index, for a handler of its events (called by code that ClassGen writes); Nothing when the form is gone.
Public Function ElementForm(ByVal Element As LongLong, ByRef Index As Integer) As Form
    Dim c As Control
    Set c = ControlAt(Element)
    Index = c.ElementIndex
    Set ElementForm = FormObject(c.FormAddress)
End Function

' Load Items(Index), where only the running program knows whether Items is a control array.
Public Sub LoadElement(ByRef Items As Variant, ByVal Index As Variant)
    Dim a As ControlArray, o As Object
    If IsArray(Items) Then
        Set o = Items(Index)
    Else
        Set o = Items
        If TypeOf o Is ControlArray Then
            Set a = o
            a.[@Load] Index
            Exit Sub
        End If
        Set o = o(Index)
    End If
    Load o
End Sub

' Load Of.Name(Index), where only the running program knows what Of has.
Public Sub LoadMember(ByVal Of As Object, ByVal Name As String, ByVal Index As Variant)
    Dim a As ControlArray, f As Form, o As Object
    If TypeOf Of Is Form Then
        Set f = Of
        f.Ready
        Set a = f.ArrayNamed(Name)
        If Not a Is Nothing Then a.[@Load] Index: Exit Sub
    End If
    Set o = CallByName(Of, Name, VbMethod Or VbGet, Index)
    Load o
End Sub

' ---------------------------------------------------------------- their windows

' WindowProc where other threads use the windows (Carry.UseForm).
Public Function CountedProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim was As LongLong, v As Visual, f As Form, used(0 To USE_TOP) As LongLong
    If hWnd = MainWindow And (Msg = RING Or (Msg = 275 And W = RING)) Then           ' WM_TIMER
        RingCame Msg = 275
    ElseIf hWnd = MainWindow And Msg = POINTED Then
#If GtkControls Then
        GtkPointers
#End If
        ShowPointer
    Else
        ' (Paint may come all the time, and a timer only after it. Only the ring: this message may be sent in the middle of something)
        If mLate <> 0 Then If SysMilliseconds() - mLate >= 10 Then RingAgain
        was = CarryTurn
        CarryTurn = 0
        Set v = VisualOf(hWnd)
        If Not v Is Nothing Then Set f = v.FormOf()
        If Not f Is Nothing Then Set f = f.RealForm()
        UseForm VarPtr(used(0)), ObjPtr(f)
        Set f = Nothing
        CountedProc = WindowProc(hWnd, Msg, W, L)
        FormUsed VarPtr(used(0))
        CarryTurn = was
    End If
End Function

' RING is a posted message, and those come before keys, the mouse, timers and Paint. When other threads call without a pause, these get a turn after
' 20 milliseconds, and DoEvents ends: the calls wait 10 milliseconds then.
Private Sub RingCame(ByVal IsTurn As Boolean)
    Dim now As LongLong, rests As Boolean
    now = SysMilliseconds()
    If mLate <> 0 And Not IsTurn Then If now - mLate < 10 Then Exit Sub
    If IsTurn Then Win32.KillTimer MainWindow, RING
    If mLate <> 0 Or now - mRingAt > 30 Then mRingsFrom = now
    mLate = 0
    mRingAt = now
    If CarryTurn <> 0 Then
        rests = now > CarryTurn
    ElseIf now - mRingsFrom >= 20 Then
        rests = OthersWait()
        If Not rests Then mRingsFrom = now
    End If
    If rests And Not IsTurn Then If Win32.SetTimer(MainWindow, RING, 10, 0) <> 0 Then mLate = now: Exit Sub
    CarryServe
End Sub

Private Sub RingAgain()
    Win32.KillTimer MainWindow, RING
    mLate = 0
    mRingsFrom = SysMilliseconds()
    mRingAt = mRingsFrom
    Win32.PostMessageW MainWindow, RING, 0, 0
End Sub

' Keys, the mouse, a timer or Paint are in the queue.
Private Function OthersWait() As Boolean
    Dim msg(0 To 5) As LongLong
    OthersWait = True
    If Win32.PeekMessageW(VarPtr(msg(0)), 0, 256, 275, 0) <> 0 Then Exit Function    ' WM_KEYFIRST to WM_TIMER
    If Win32.PeekMessageW(VarPtr(msg(0)), 0, 512, 526, 0) <> 0 Then Exit Function    ' the mouse
    If Win32.PeekMessageW(VarPtr(msg(0)), 0, 160, 173, 0) <> 0 Then Exit Function    ' and on the frame
    OthersWait = Win32.PeekMessageW(VarPtr(msg(0)), 0, 15, 15, 0) <> 0               ' WM_PAINT
End Function

' Every window of a form and of a control, and the hidden one.
Public Function WindowProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim v As Visual, native As LongLong, r As LongLong, dark As Boolean
    If [@Handled]("Visual", "WindowMessage") Then
        If MessageTold(hWnd, Msg, W, L, r) Then WindowProc = r: Exit Function
    End If
    If Msg = 32769 Then FocusMoves: Exit Function            ' WM_APP + 1: see FocusCame
#If GtkControls Then
    If Msg = GTKRING And hWnd = MainWindow Then GtkRang: Exit Function
#End If
    If CarryProc <> 0 And (Msg = 7 Or Msg = 8) Then If Win32.CallWindowProcW(CarryProc, hWnd, Msg, W, L) <> 0 Then Exit Function
    If DragProc <> 0 Then
        If hWnd = MainWindow Or Msg = 513 Or Msg = 515 Then If Win32.CallWindowProcW(DragProc, hWnd, Msg, W, L) <> 0 Then Exit Function
    End If
    If OleProc <> 0 Then
        If Msg = 513 Or Msg = 2 Then If Win32.CallWindowProcW(OleProc, hWnd, Msg, W, L) <> 0 Then Exit Function      ' (2: WM_DESTROY)
    End If
    If MenuFrame <> 0 Then
        If hWnd = MenuFrame Then If Win32.CallWindowProcW(MenuProc, hWnd, Msg, W, L) <> 0 Then WindowProc = MenuResult: Exit Function
    End If
    Set v = VisualOf(hWnd)
    If v Is Nothing Then
        If hWnd = MainWindow And MainWindow <> 0 Then
            If Msg = 16 And hWnd <> mClosing Then CloseAsked: Exit Function               ' WM_CLOSE
            If ProjectCarried Then If Msg = CLOSES Then UnloadAll: Exit Function
            If Msg = 17 Then                                  ' WM_QUERYENDSESSION
                If EndSession(W) Then WindowProc = 1
                Exit Function
            ElseIf Msg = 22 And W <> 0 Then                   ' WM_ENDSESSION: it ends now
                Runtime.SessionOver = True
                If ProjectCarried Then
                    CarryEnds AddressOf EndsHere
                Else
                    UnloadAll
                End If
                Exit Function
            End If
        End If
        WindowProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
        Exit Function
    End If
    If hWnd <> v.Handle Then native = v.PartProc(hWnd)
    If ProjectStyled <> 0 Then
        ' WM_NCPAINT: today's look has no sunken edges; the windows of Windows' own controls know that themselves, but not on a dark BackColor
        If Msg = 133 Then dark = IsDark(RealColor(v.OwnBack))
        If Msg = 133 And (native <> 0 Or v.NativeProc = 0 Or dark) Then
            If (Win32.GetWindowLongPtrW(hWnd, -20) And 512) <> 0 And (Win32.GetWindowLongPtrW(hWnd, -16) And &H40C00000) = &H40000000 And StylesOn(hWnd) Then
                If native = 0 Then native = v.NativeProc
                If native = 0 Then WindowProc = Win32.DefWindowProcW(hWnd, Msg, W, L) Else WindowProc = Win32.CallWindowProcW(native, hWnd, Msg, W, L)
                StyledFrame hWnd, RealColor(v.OwnBack)
                Exit Function
            End If
        End If
    End If
    If native <> 0 Then
        If v.PartMessage(hWnd, Msg, W, L, r) Then WindowProc = r: Exit Function
    Else
        native = v.NativeProc
        If v.OnMessage(Msg, W, L, r) Then WindowProc = r: Exit Function
    End If
    If native = 0 Then
        WindowProc = v.Rest(hWnd, Msg, W, L)
    Else
        WindowProc = Win32.CallWindowProcW(native, hWnd, Msg, W, L)
    End If
    If Msg = 130 Then r = Win32.RemovePropW(hWnd, StrPtr(MARK))          ' WM_NCDESTROY
End Function

' WindowMessage: True when the program dealt with it. (While a form is being made there is none: nothing on it can be used yet.)
Private Function MessageTold(ByVal hWnd As LongLong, ByRef Msg As Long, ByRef W As LongPtr, ByRef L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim v As Visual, f As Form
    Set v = VisualOf(hWnd)
    If v Is Nothing Then Exit Function
    If v.Handle <> hWnd Then Exit Function
    Set f = v.FormOf()
    If f Is Nothing Then Exit Function
    If Not f.IsMaking Then MessageTold = v.RaiseMessage(Msg, W, L, Result)
End Function

' The session is ending, or on Linux another process asks the program to end (Signal 15, SIGTERM): True when every form lets itself be unloaded.
' (Windows always gives 0 there.)
Private Function EndSession(ByVal Signal As LongLong) As Boolean
    Dim f As Form, mode As Integer
    EndSession = True
    mode = vbAppWindows
    If Signal = 15 Then mode = vbAppTaskManager
    If ProjectCarried Then If NoForms() Then Exit Function
    For Each f In Loaded
        If Not f.AskUnload(mode) Then EndSession = False: Exit Function
    Next
#If GtkControls Then
    EndSession = GtkMayEnd(mode)
#End If
End Function

' WM_CLOSE to the hidden window: taskkill, the Task Manager and installers send it to end the program. It is as if the user closed all forms: each is asked, and when none
' says no, all are unloaded. The window itself stays: it has the timers, and other threads ring there. (A component in another program is not meant.)
Private Sub CloseAsked()
    Dim t As LongLong, since As LongLong
    If ServeInstance <> 0 And ServeLoop = 0 Then Exit Sub
    If Runtime.SessionOver Then Exit Sub
    If AtomicCompareExchange(mAsking, 1, 0) <> 0 Then Exit Sub
    If ProjectCarried Then
        ' (each thread with forms has such a window and gets the message: the first one asks the forms of all)
        since = Win32.GetMessageTime()
        since = since - mAskedAt
        If Win32.InSendMessage() <> 0 Or mAskedAt = 0 Or since > 0 Or since < -2000000000 Then
            If AskAll() Then TellHomes DOOR_CLOSE: UnloadAll
            t = SysMilliseconds()
            mAskedAt = MemLong(VarPtr(t))
        End If
    Else
        If EndSession(15) Then UnloadAll
    End If
    AtomicExchange mAsking, 0
End Sub

' Every form of the program lets itself be unloaded. (One whose thread ends meanwhile does.)
Private Function AskAll() As Boolean
    Dim f As Form
    On Error GoTo Gone
#If GtkControls Then
    Dim o As Object
    For Each o In EveryForm()
        If TypeOf o Is GtkForm Then
            If Not GtkFormAt(ObjPtr(o)).AskUnload(vbAppTaskManager) Then Exit Function
        Else
            Set f = o
            If Not f.AskUnload(vbAppTaskManager) Then Exit Function
        End If
    Next
#Else
    For Each f In AllForms()
        If Not f.AskUnload(vbAppTaskManager) Then Exit Function
    Next
#End If
    AskAll = True
    Exit Function
Gone:
    If Err.Number = 364 Then Resume Next
    Err.Raise Err.Number, Err.Source, Err.Description
End Function

' (Carry.CarryEnds) The program ends. What 0: the forms of this thread are unloaded, and its boxes are closed; 1: all threads have done that.
Private Function EndsHere(ByVal What As LongLong) As Long
    If What = 0 Then UnloadAll
    Win32.EndWindows What
End Function

' No thread has a form.
Public Function NoneLoaded() As Boolean
    NoneLoaded = (mAllCount = 0)
End Function

' True when no form is loaded: nothing else asks the program or ends it when the session does.
Public Function NoForms() As Boolean
    NoForms = True
    If Not Loaded Is Nothing Then NoForms = (Loaded.Count = 0)
#If GtkControls Then
    If Not GtkForms Is Nothing Then If GtkForms.Count > 0 Then NoForms = False
#End If
End Function

Private Sub UnloadAll()
    Dim f As Form, done As Boolean
    ' (a thread at its end, whose list is gone, hears of the program's end too: its hidden window is still there)
    If ProjectCarried Then If NoForms() Then Exit Sub
    For Each f In Loaded
        done = f.UnloadAsked()
    Next
#If GtkControls Then
    GtkUnloadAll
    ' (the loop that waits for a message sees that no form is left: no message comes of theirs)
    Win32.PostMessageW MainWindow, GTKRING, 0, 0
#End If
End Sub

' ---------------------------------------------------------------- messages

' In a program with threads: F is loaded, or no longer. The first thread of a server, which waits for the program's end, is told of the last.
Public Sub CountForm(ByVal F As Form, ByVal Comes As Boolean)
    Dim i As Long, k As Long, n As Long
    SysLockEnter mAllGate
    If Comes Then
        If mAllCount = 0 Then ReDim mAllForms(0 To 15)
        If mAllCount > UBound(mAllForms) Then ReDim Preserve mAllForms(0 To 2 * mAllCount - 1)
        mAllForms(mAllCount) = ObjPtr(F)
        mAllCount = mAllCount + 1
    Else
        For i = 0 To mAllCount - 1
            If k > 0 Then mAllForms(i - 1) = mAllForms(i) Else If mAllForms(i) = ObjPtr(F) Then k = 1
        Next
        mAllCount = mAllCount - k
    End If
    n = mAllCount
    SysLockLeave mAllGate
    If n = 0 Then If FormsGone <> 0 Then k = ComCall(FormsGone, -1)
End Sub

Public Function AllForms() As Collection
    If ProjectLanes Then
        If Loaded Is Nothing Then Set Loaded = New Collection
        Set AllForms = Loaded
        Exit Function
    End If
    Set AllForms = FormsNow(False)
End Function

' Those of all threads, in the order of loading. GtkToo: also the forms that GTK draws.
Private Function FormsNow(ByVal GtkToo As Boolean) As Collection
    Dim i As Long, c As Collection, n As Long, a() As LongLong, f As Object
    Set c = New Collection
    Do
        ReDim a(0 To n)
        SysLockEnter mAllGate
        n = mAllCount
        If n <= UBound(a) Then
            For i = 0 To n - 1
                a(i) = mAllForms(i)
                ObjAddRef a(i) And -2
            Next
        End If
        SysLockLeave mAllGate
    Loop While n > UBound(a)
    For i = 0 To n - 1
        MemLongLong(VarPtr(f)) = a(i) And -2                                ' (its count goes along)
        If GtkToo Or (a(i) And 1) = 0 Then c.Put f
        Set f = Nothing
    Next
    Set FormsNow = c
End Function

#If GtkControls Then
' As CountForm, for the form at Address, which GTK draws: 1 is added to mark it.
Public Sub CountGtk(ByVal Address As LongLong, ByVal Comes As Boolean)
    Dim i As Long, k As Long, n As Long
    SysLockEnter mAllGate
    If Comes Then
        If mAllCount = 0 Then ReDim mAllForms(0 To 15)
        If mAllCount > UBound(mAllForms) Then ReDim Preserve mAllForms(0 To 2 * mAllCount - 1)
        mAllForms(mAllCount) = Address + 1
        mAllCount = mAllCount + 1
    Else
        If mFront = Address + 1 Then mFront = 0
        For i = 0 To mAllCount - 1
            If k > 0 Then mAllForms(i - 1) = mAllForms(i) Else If mAllForms(i) = Address + 1 Then k = 1
        Next
        mAllCount = mAllCount - k
    End If
    n = mAllCount
    SysLockLeave mAllGate
    If n = 0 Then If FormsGone <> 0 Then k = ComCall(FormsGone, -1)
End Sub

' The one at Address is the active form of the program.
Public Sub GtkInFront(ByVal Address As LongLong)
    Dim k As LongLong
    k = AtomicExchange(mFront, Address + 1)
End Sub

' The form of GTK's that is active or was so last, when none of the others was it later.
Public Function GtkFrontForm() As GtkForm
    Dim i As Long
    SysLockEnter mAllGate
    If (mFront And 1) <> 0 Then
        For i = 0 To mAllCount - 1
            If mAllForms(i) = mFront Then Set GtkFrontForm = GtkFormAt(mFront - 1): Exit For
        Next
    End If
    SysLockLeave mAllGate
End Function

' The forms of both sets, of all threads, in the order of loading.
Public Function EveryForm() As Collection
    If ProjectLanes Then Set EveryForm = GtkAndOthers(AllForms()) Else Set EveryForm = FormsNow(True)
End Function
#End If

' After Main, while a form is loaded (Runtime.FormLoop). Block -1 only asks how many there are, -2 the same and 1 more when this thread has
' the forms, 0 when it has not.
Public Function FormsRun(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    If ProjectHomes Then
        If Block = -1 Then FormsRun = AtomicAdd(mAllCount, 0): Exit Function
        If Block = -3 Then
            If Not NoForms() Then UnloadAll
            Exit Function
        End If
        If Block = -2 And GuiThread <> 0 And NoForms() Then FormsRun = 1: Exit Function
    End If
#If GtkControls Then
    If Block = -1 Then FormsRun = Loaded.Count + GtkFormCount(): Exit Function
    If GuiThread <> Win32.GetCurrentThreadId() Then Exit Function
    If Block = -2 Then FormsRun = Loaded.Count + GtkFormCount() + 1: Exit Function
    Do Until NoForms()
        NextMessage
    Loop
#Else
    If Block = -1 Then FormsRun = Loaded.Count: Exit Function
    If GuiThread <> Win32.GetCurrentThreadId() Then Exit Function
    If Block = -2 Then FormsRun = Loaded.Count + 1: Exit Function
    Do While Loaded.Count > 0
        NextMessage
    Loop
#End If
End Function

' Waits for a message and does what it says.
Public Sub NextMessage()
    Dim msg(0 To 5) As LongLong           ' MSG: window at 0, message at 8, wParam at 16, lParam at 24
    If Win32.PeekMessageW(VarPtr(msg(0)), 0, 0, 0, 1) = 0 Then
#If DebugBuild Then
        If DebugIdle() Then Exit Sub
#End If
        If ProjectCarried Then
            ' (no ring is needed for what came before this)
            If CarryPending() Then ServeOpen: Exit Sub
        End If
        Win32.WaitMessage
    Else
        MessageTaken 0, VarPtr(msg(0))
    End If
End Sub

' In a loop of the program's own all calls of other threads are done, also when this one has a lock.
Private Sub ServeOpen()
    Dim opened As Long
    opened = CarryOpen
    CarryOpen = 1
    CarryServe
    CarryOpen = opened
End Sub

' The parts of MessageTaken where other threads use the windows: what an event in them was of is in use until each is over (Carry.UseForm).
Private Function KeyCarried(ByVal Msg As LongLong) As Boolean
    Dim used(0 To USE_TOP) As LongLong
    UseForm VarPtr(used(0)), 0
    KeyCarried = KeyDone(Msg)
    FormUsed VarPtr(used(0))
End Function

Private Sub InputOver()
    Dim used(0 To USE_TOP) As LongLong, k As Long
    UseForm VarPtr(used(0)), 0
    If HostProc <> 0 Then k = ComCall(HostProc, -1, 0, 0)
    If BoxProc <> 0 Then k = ComCall(BoxProc, -1, 0, 0)
    FocusMoves
    FormUsed VarPtr(used(0))
End Sub

Private Sub DataCarried()
    Dim used(0 To USE_TOP) As LongLong, k As Long
    UseForm VarPtr(used(0)), 0
    k = ComCall(DataProc, -1, 0, 3, 0)
    FormUsed VarPtr(used(0))
End Sub

Private Function TakenCarried(ByVal Msg As LongLong) As Long
    Dim k As Long, opened As Long
    If Msg = 1 Then CarryServe: Exit Function
    If GuiThread <> Win32.GetCurrentThreadId() Then
        If Msg = 0 Then Exit Function
        Win32.TranslateMessage Msg
        Win32.DispatchMessageW Msg
        Exit Function
    End If
    If Msg <> 0 Then
        If Not KeyCarried(Msg) Then
            Win32.TranslateMessage Msg
            If BeforeCall <> 0 And CrossProc <> 0 Then k = ComCall(CrossProc, -1, CROSS_TELLS, 0, MemLongLong(Msg), 0)
            ByMessage = (k <> 0)
            opened = CarryOpen
            CarryOpen = 1
            Win32.DispatchMessageW Msg
            CarryOpen = opened
            ByMessage = False
        End If
        Select Case MemLong(Msg + 8)
        Case 256 To 265, 512 To 526, 577 To 590: InputOver
        End Select
    End If
    If DataProc <> 0 Then DataCarried
End Function

' A message was taken from the queue: also by DoEvents (Runtime.FormMessage; ObjDefault gives the thread's block first). Msg 0: DoEvents is done, 1: a box is.
Public Function MessageTaken(ByVal Block As LongLong, ByVal Msg As LongLong) As Long
    Dim k As Long
    If ProjectCarried Then MessageTaken = TakenCarried(Msg): Exit Function
    If GuiThread = Win32.GetCurrentThreadId() Then
        If Msg = 0 Then
            If DataProc <> 0 Then k = ComCall(DataProc, -1, 0, 3, 0)
            Exit Function
        End If
        If Not KeyDone(Msg) Then
            Win32.TranslateMessage Msg
            Win32.DispatchMessageW Msg
        End If
        ' (after keys and the mouse at once; else when its message comes: Show of a UserControl is before it)
        Select Case MemLong(Msg + 8)
        Case 256 To 265, 512 To 526, 577 To 590
            If HostProc <> 0 Then k = ComCall(HostProc, -1, 0, 0)
            If BoxProc <> 0 Then k = ComCall(BoxProc, -1, 0, 0)
            FocusMoves
        End Select
        If DataProc <> 0 Then k = ComCall(DataProc, -1, 0, 3, 0)
    ElseIf Msg <> 0 Then
        Win32.TranslateMessage Msg
        Win32.DispatchMessageW Msg
    End If
End Function

' DoEvents of another thread: Data controls see what it did with their records.
Public Sub DataLook()
    Dim k As Long
    k = ComCall(DataProc, -1, 0, 3, 0)
End Sub

' The same key, which a container asks an ActiveX control about before its window gets it (Msg: its MSG).
Public Function KeyGiven(ByVal Msg As LongLong) As Boolean
    Dim k As Long
    If ProjectCarried Then
        KeyGiven = KeyCarried(Msg)
        InputOver
        Exit Function
    End If
    KeyGiven = KeyDone(Msg)
    If HostProc <> 0 Then k = ComCall(HostProc, -1, 0, 0)
    If BoxProc <> 0 Then k = ComCall(BoxProc, -1, 0, 0)
    FocusMoves
End Function

' (a key in an ActiveX control is that control's first)
Private Function KeyDone(ByVal Msg As LongLong) As Boolean
    Dim h As LongLong
    h = MemLongLong(Msg)
    If HostProc <> 0 Then If ComCall(HostProc, -1, Msg, VarPtr(h)) <> 0 Then KeyDone = True: Exit Function
    If BoxProc <> 0 Then If ComCall(BoxProc, -1, Msg, VarPtr(h)) <> 0 Then KeyDone = True: Exit Function
    KeyDone = KeyTaken(Msg, h, MemLong(Msg + 8), MemLongLong(Msg + 16))
End Function

' The address of the form or control that had GotFocus last.
Public Function FocusHolder() As LongLong
    FocusHolder = mFocus
End Function

' The keys that a form uses itself: Tab, the arrows on a button, Enter and Esc for a default and a cancel button, Alt with an
' underlined letter. The control with the focus never hears of them.
Private Function KeyTaken(ByVal Place As LongLong, ByVal hWnd As LongLong, ByVal Msg As Long, ByVal Key As LongLong) As Boolean
    Dim v As Visual, f As Form, r As Form, isAlt As Boolean, isCtrl As Boolean, k As Long
    If Dragging And Msg >= 256 And Msg <= 262 Then KeyTaken = True: Exit Function
    If Msg = 257 And mTakenKey <> 0 Then            ' WM_KEYUP
        If Key = mTakenKey Then mTakenKey = 0: KeyTaken = True
        Exit Function
    End If
    If Msg <> 256 And Msg <> 260 And Msg <> 258 Then Exit Function ' WM_KEYDOWN, WM_SYSKEYDOWN, WM_CHAR
    If Msg <> 258 Then mTakenKey = 0: MenuKeyOver = False
    Set v = VisualOf(hWnd)
    If v Is Nothing Then Exit Function
    Set f = v.FormOf()
    If f Is Nothing Then Exit Function
    isAlt = (Msg = 260)
    isCtrl = Win32.GetKeyState(17) < 0
    Set r = f.RealForm()
    If r.HasMenus Then
        k = MenuKeys(Msg, Key)
        If k <> 0 Then If r.Shortcut(k) Then KeyTaken = True: Exit Function
        If v.FormOf() Is Nothing Then KeyTaken = True: Exit Function
    End If
    If Msg = 258 Then Exit Function
    If isAlt Then
        If Key > 18 And Not isCtrl Then KeyTaken = r.AccessKey(Win32.MapVirtualKeyW(Key, 2))
    ElseIf isCtrl Then
        KeyTaken = r.FrameKey(Place)
        If KeyTaken Then mTakenKey = Key
    Else
        If v.KeepsKey(Key) Then Exit Function
        Select Case Key
        Case 9: KeyTaken = f.MoveFocus(v, Win32.GetKeyState(16) < 0)
        Case 37, 38: If v.ArrowsMove Then KeyTaken = f.MoveByArrow(ControlAt(ObjPtr(v)), True)
        Case 39, 40: If v.ArrowsMove Then KeyTaken = f.MoveByArrow(ControlAt(ObjPtr(v)), False)
        Case 13: KeyTaken = f.EnterKey(v)
        Case 27: KeyTaken = f.EscKey()
        End Select
        If KeyTaken Then mTakenKey = Key
    End If
End Function

' The shortcut of a menu that a key means now (MenuAccelConstants), 0 for none. Ctrl with a letter counts when it becomes a character,
' after its KeyDown; the other keys before (as VB6).
Private Function MenuKeys(ByVal Msg As Long, ByVal Key As LongLong) As Long
    Dim held As Long
    held = ShiftNow()
    If Msg = 258 Then
        If held = 2 And Key >= 1 And Key <= 26 Then MenuKeys = Key
        Exit Function
    End If
    Select Case Key
    Case 112 To 123                                 ' F1 to F12, but not F10
        If Key = 121 Or held > 3 Then Exit Function
        If (held And 1) <> 0 Then MenuKeys = 22
        If (held And 2) <> 0 Then MenuKeys = MenuKeys + 11
        MenuKeys = MenuKeys + Key - 85 + (Key > 121)
    Case 45                                         ' Ins
        If held = 2 Then MenuKeys = 71
        If held = 1 Then MenuKeys = 72
    Case 46                                         ' Del
        If held < 2 Then MenuKeys = 73 + held
    Case 8
        If held = 4 Then MenuKeys = 75
    End Select
End Function

' Shift 1, Ctrl 2, Alt 4: what is held now.
Public Function ShiftNow() As Integer
    If Win32.GetKeyState(16) < 0 Then ShiftNow = 1
    If Win32.GetKeyState(17) < 0 Then ShiftNow = ShiftNow Or 2
    If Win32.GetKeyState(18) < 0 Then ShiftNow = ShiftNow Or 4
End Function

' ---------------------------------------------------------------- focus and activation

' A window got the focus. Its events come from the message loop, not from inside the statement that moved the focus; Screen knows it at once (as VB6).
Public Sub FocusCame(ByVal hWnd As LongLong)
    Dim k As Long, v As Visual, f As Form, i As LongLong
    If hWnd <> -1 Then Set v = VisualOf(hWnd)
    If Not v Is Nothing Then Set f = v.FormOf()
    If Not f Is Nothing Then
        mFocusForm = ObjPtr(f.RealForm())
        If ProjectCarried Then i = AtomicExchange(mFront, mFocusForm)
    End If
#If GtkControls Then
    If Not f Is Nothing Then GtkLeft
#End If
    If mMoveCount > UBound(mMoves) Then ReDim Preserve mMoves(0 To mMoveCount * 2)
    mMoves(mMoveCount) = hWnd
    mMoveCount = mMoveCount + 1
    If mMoveCount = 1 Then k = Win32.PostMessageW(MainWindow, 32769, 0, 0)
End Sub

Public Sub FocusMoves()
    Dim hWnd As LongLong, i As Long
    Do While mMoveCount > 0
        hWnd = mMoves(0)
        For i = 1 To mMoveCount - 1: mMoves(i - 1) = mMoves(i): Next
        mMoveCount = mMoveCount - 1
        If hWnd = -1 Then FocusGone Else FocusEvents hWnd
    Loop
End Sub

' The focus went from an ActiveX control to a window of its container.
Private Sub FocusGone()
    Dim old As Visual, c As Control
    Set old = VisualAt(mFocus)
    mFocus = 0
    If Not old Is Nothing Then old.RaiseLostFocus
    Do While mPathCount > 0
        mPathCount = mPathCount - 1
        Set c = ControlAt(mPath(mPathCount))
        If Not c Is Nothing Then c.RaiseExit: c.RaiseLostFocus
    Loop
End Sub

' The UserControls around F (itself one of them), the outermost first; returns how many.
Private Function PathTo(ByVal F As Form, Path() As LongLong) As Long
    Dim c As Control, n As Long, i As Long, x As LongLong
    ReDim Path(0 To 7)
    Do
        Set c = F.Host()
        If c Is Nothing Then Exit Do
        If n > UBound(Path) Then ReDim Preserve Path(0 To n * 2)
        Path(n) = ObjPtr(c)
        n = n + 1
        Set F = c.FormOf()
    Loop Until F Is Nothing
    For i = 0 To n \ 2 - 1
        x = Path(i): Path(i) = Path(n - 1 - i): Path(n - 1 - i) = x
    Next
    PathTo = n
End Function

' LostFocus, Deactivate, Activate, GotFocus: those that the new focus means. (Into and out of UserControls: vb6-lang/23-components.md "Focus".)
Private Sub FocusEvents(ByVal hWnd As LongLong)
    Dim v As Visual, f As Form, old As Visual, was As Form, top As Form, path() As LongLong, n As Long, k As Long, i As Long, c As Control
    Set v = VisualOf(hWnd)
    If v Is Nothing Then Exit Sub
    If ObjPtr(v) = mFocus Then Exit Sub
    Set f = v.FormOf()
    If f Is Nothing Then Exit Sub
    n = PathTo(f, path)
    Do While k < n And k < mPathCount
        If path(k) <> mPath(k) Then Exit Do
        k = k + 1
    Loop
    For i = k To n - 1
        ControlAt(path(i)).RaiseEnter
        If v.Handle <> hWnd Then Exit Sub
    Next
    Set old = VisualAt(mFocus)
    mFocus = 0
    If Not old Is Nothing Then old.RaiseLostFocus
    Do While mPathCount > k
        mPathCount = mPathCount - 1
        Set c = ControlAt(mPath(mPathCount))
        If Not c Is Nothing Then c.RaiseExit: c.RaiseLostFocus
    Loop
    If v.Handle <> hWnd Then Exit Sub
    Set f = f.RealForm()
    Set top = f.TopForm
    If ObjPtr(top) <> mActive Then
        Set was = FormObject(mActive)
        mActive = 0
        If Not was Is Nothing Then was.RaiseDeactivate
        If v.Handle <> hWnd Then Exit Sub
        mActive = ObjPtr(top)
        top.RaiseActivate
        If v.Handle <> hWnd Then Exit Sub
    End If
    If Not top Is f And ObjPtr(f) <> mActiveChild Then
        Set was = FormObject(mActiveChild)
        mActiveChild = 0
        If Not was Is Nothing Then was.RaiseDeactivate
        If v.Handle <> hWnd Then Exit Sub
        mActiveChild = ObjPtr(f)
        f.RaiseActivate
    End If
    For i = k To n - 1
        If v.Handle <> hWnd Then Exit Sub
        If i > UBound(mPath) Then ReDim Preserve mPath(0 To i * 2)
        mPath(i) = path(i)
        mPathCount = i + 1
        ControlAt(path(i)).RaiseGotFocus
    Next
    ' (a handler may have unloaded the form, and loaded it again)
    If v.Handle <> hWnd Then Exit Sub
    mFocus = ObjPtr(v)
    v.RaiseGotFocus
    If v.Handle = hWnd Then v.FocusSettled
End Sub

' The object goes, or loses its window: it gets no more events of focus.
Public Sub ForgetFocus(ByVal Address As LongLong)
    Dim i As Long
    If mFocus = Address Then mFocus = 0
    If mActive = Address Then mActive = 0
    If mFocusForm = Address Then mFocusForm = 0
    If mActiveChild = Address Then mActiveChild = 0
    For i = 0 To mPathCount - 1
        If mPath(i) = Address Then mPath(i) = 0
    Next
End Sub

' Windows' own pointer for a MousePointer 1 to 15.
Public Function CursorOf(ByVal Pointer As Long) As LongLong
    Dim n As Long
    Select Case Pointer
    Case 1, 4: n = 12
    Case 2: n = 15
    Case 3: n = 13
    Case 5, 15: n = 146
    Case 6: n = 143
    Case 7: n = 145
    Case 8: n = 142
    Case 9: n = 144
    Case 10: n = 16
    Case 11: n = 14
    Case 12: n = 148
    Case 13: n = 150
    Case 14: n = 151
    End Select
    CursorOf = Win32.LoadCursorW(0, 32500 + n)
End Function

' Screen's pointer changed.
Public Sub ScreenPointed()
    ShowPointer
    If ProjectCarried Then TellHomes DOOR_POINT
End Sub

Public Function ScreenIconNow() As StdPicture
    SysLockEnter mIconGate
    Set ScreenIconNow = ScreenIcon
    SysLockLeave mIconGate
End Function

Public Sub PutScreenIcon(ByVal NewIcon As StdPicture)
    Dim was As StdPicture
    SysLockEnter mIconGate
    Set was = ScreenIcon
    Set ScreenIcon = NewIcon
    SysLockLeave mIconGate
End Sub

' A MousePointer or MouseIcon changed: seen at once when the mouse is over a window of the program, also while it rests.
' While a button is held down it is the pointer of the control that has the mouse, wherever the mouse is.
Public Sub ShowPointer()
    Dim p As LongLong, h As LongLong
    h = Win32.GetCapture()
    If h = 0 Then
        Win32.GetCursorPos VarPtr(p)
        h = Win32.WindowFromPoint(p)
    End If
    If Not VisualOf(h) Is Nothing Then Win32.SendMessageW h, 32, h, 33554433        ' WM_SETCURSOR: HTCLIENT, WM_MOUSEMOVE
End Sub

' ---------------------------------------------------------------- the mouse

' The messages that a form, a PictureBox and a Frame give to their Board: WM_SETCURSOR, WM_DRAWITEM, WM_COMMAND, WM_HSCROLL, WM_VSCROLL,
' WM_CTLCOLOREDIT, WM_CTLCOLORLISTBOX, WM_CTLCOLORBTN, WM_CTLCOLORSCROLLBAR, WM_CTLCOLORSTATIC, WM_CONTEXTMENU, the mouse.
Public Function ForBoard(ByVal Msg As Long) As Boolean
    Select Case Msg
    Case 32, 43, 78, 123, 273, 276, 277, 307, 308, 309, 311, 312, 512 To 526, 533, 673, 675: ForBoard = True
    End Select
End Function

' Windows will say when the mouse leaves the window (WM_MOUSELEAVE).
Public Sub AskLeave(ByVal hWnd As LongLong)
    Dim t(0 To 2) As LongLong                      ' TRACKMOUSEEVENT
    If [@Handled]("@CARRY", "") Then If Bares > 0 Then If Not BareFormOf(VisualOf(hWnd)) Is Nothing Then Exit Sub          ' (Carrier sees to that)
    t(0) = 24 + 2 * 4294967296^: t(1) = hWnd       ' TME_LEAVE
    Win32.TrackMouseEvent VarPtr(t(0))
End Sub

' The mouse is on Target now, at a place of that window: Windows is to say when it rests (WM_MOUSEHOVER). It does so once each time it rests.
Public Sub HoverMove(ByVal hWnd As LongLong, ByVal Target As LongLong, ByVal X As Long, ByVal Y As Long)
    Dim t(0 To 2) As LongLong                      ' TRACKMOUSEEVENT
    If [@Handled]("@CARRY", "") Then If Bares > 0 Then If Not BareFormOf(VisualOf(hWnd)) Is Nothing Then Exit Sub
    If Target = mHover Then If mHoverWaits Or (Abs(X - mHoverX) <= 4 And Abs(Y - mHoverY) <= 4) Then Exit Sub
    mHover = Target
    mHoverWaits = True
    t(0) = 24 + 3 * 4294967296^: t(1) = hWnd: t(2) = &HFFFFFFFF^                 ' TME_HOVER, TME_LEAVE; HOVER_DEFAULT
    Win32.TrackMouseEvent VarPtr(t(0))
End Sub

' It rests.
Public Sub HoverDone(ByVal X As Long, ByVal Y As Long)
    mHoverWaits = False
    mHoverX = X: mHoverY = Y
End Sub

' It has left.
Public Sub HoverGone()
    mHover = 0
    mHoverWaits = False
End Sub

' The wheel's message: its place in the window in pixels, its notches, and W for another number of them.
Public Sub WheelPlace(ByVal hWnd As LongLong, ByVal L As LongLong, ByRef X As Long, ByRef Y As Long)
    Dim p(0 To 1) As Long
    p(0) = PlaceIn(L, 0): p(1) = PlaceIn(L, 16)
    Win32.ScreenToClient hWnd, VarPtr(p(0))
    X = p(0): Y = p(1)
End Sub

Public Function Turned(ByVal W As LongLong) As Single
    Turned = PlaceIn(W, 16) / 120
End Function

Public Function TurnedBy(ByVal W As LongLong, ByVal Delta As Single) As LongLong
    If Delta > 270 Then Delta = 270
    If Delta < -270 Then Delta = -270
    TurnedBy = (W And 65535) Or (CLngLng(Delta * 120) And 65535) * 65536
End Function

' One of the two places in lParam: Bits 0 across, 16 down.
Public Function PlaceIn(ByVal L As LongLong, ByVal Bits As Long) As Long
    If Bits = 16 Then L = L \ 65536
    PlaceIn = L And 65535
    If PlaceIn > 32767 Then PlaceIn = PlaceIn - 65536
End Function

' The button of a message, as vbLeftButton and the others.
Public Function ButtonOf(ByVal Msg As Long) As Integer
    Select Case Msg
    Case 513 To 515: ButtonOf = 1
    Case 516 To 518: ButtonOf = 2
    Case 519 To 521: ButtonOf = 4
    End Select
End Function

' A side button, from wParam: vbXButton1 or vbXButton2.
Public Function SideOf(ByVal W As LongLong) As Integer
    SideOf = IIf((W And &H20000) <> 0, 16, 8)
End Function

' One of the buttons Which is still down.
Public Function StillDown(ByVal Which As Long) As Boolean
    If (Which And 1) <> 0 Then StillDown = Win32.GetKeyState(1) < 0
    If (Which And 2) <> 0 Then If Win32.GetKeyState(2) < 0 Then StillDown = True
    If (Which And 4) <> 0 Then If Win32.GetKeyState(4) < 0 Then StillDown = True
End Function

' All that are held, from wParam.
Public Function HeldButtons(ByVal W As LongLong) As Integer
    HeldButtons = W And 3
    If (W And 16) <> 0 Then HeldButtons = HeldButtons Or 4
    If (W And 32) <> 0 Then HeldButtons = HeldButtons Or 8
    If (W And 64) <> 0 Then HeldButtons = HeldButtons Or 16
End Function

' The letter after the first single & in a caption, in capitals: 0 when there is none.
Public Function AccessLetter(ByVal Text As String) As Long
    Dim i As Long
    i = 1
    Do
        i = InStr(i, Text, "&")
        If i = 0 Or i >= Len(Text) Then Exit Function
        If Mid$(Text, i + 1, 1) <> "&" Then Exit Do
        i = i + 2
    Loop
    AccessLetter = AscW(UCase$(Mid$(Text, i + 1, 1)))
End Function
