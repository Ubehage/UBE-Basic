VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Data"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "Negotiate"
' VB6's Data control (vb6-lang/22-controls-b.md "Data control"): four buttons that go through the records of a database, which other controls show.
' The database is DAO's (Microsoft's Access Database Engine); without that, and on Linux, every open gives error 429.
Option Explicit
Inherits Control
Hides Click DblClick GotFocus LostFocus KeyDown KeyPress KeyUp Validate CompositionBegin CompositionChange CompositionEnd
Hides TabIndex TabStop CausesValidation SetFocus hWnd HelpContextID OLEDragMode

Public Event Error(DataErr As Integer, Response As Integer)
Public Event Reposition()
Public Event Validate(Action As Integer, Save As Integer)
Public Event Resize()

Private Const SIDE As Long = 19   ' the width of a button, in pixels

Private mCaption As String
Private mAlign As Long
Private mRank As Long
Private mFirst As Long            ' BOFAction
Private mLast As Long             ' EOFAction
Private mConnect As String
Private mFile As String           ' DatabaseName
Private mSource As String         ' RecordSource
Private mType As Long             ' RecordsetType
Private mOptions As Long
Private mAlone As Boolean         ' Exclusive
Private mReads As Boolean         ' ReadOnly
Private mEngineType As Long       ' DefaultType
Private mCursors As Long          ' DefaultCursorType
Private mBase As Object           ' the database, Nothing: none is open
Private mBaseIs As String         ' and what it was opened with
Private mSet As DataSet
Private mFeed As Feed
Private mDown As Long             ' the button (1 to 4) that the mouse holds,
Private mIn As Boolean            ' and it is on it
Private mWide As Long
Private mHigh As Long
Private mTold As Boolean          ' its first Resize was raised

' ---------------------------------------------------------------- its life

Friend Sub Reset()
    ResetShared vbWindowText, vbWindowBackground
    mCaption = OwnName: mAlign = 0: mFirst = 0: mLast = 0: mConnect = "Access 2000;": mFile = "": mSource = "": mType = 1: mOptions = 0
    mAlone = False: mReads = False: mEngineType = 2: mCursors = 0: mDown = 0
    If BoxAddress = FormAddress Then If FormObject(FormAddress).AlignsAll Then mAlign = 1: mRank = FormObject(FormAddress).NextDock()
    DataProc = AddressOf Feeds.DataTell
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As Data
    CopyControl Other
    Set o = Other
    mCaption = o.Caption: mAlign = o.Align: mRank = o.DockRank: mFirst = o.BOFAction: mLast = o.EOFAction: mConnect = o.Connect
    mFile = o.DatabaseName: mSource = o.RecordSource: mType = o.RecordsetType: mOptions = o.Options: mAlone = o.Exclusive: mReads = o.ReadOnly
    mEngineType = o.DefaultType: mCursors = o.DefaultCursorType
End Sub

Friend Sub StartSize()
    StartAs 1140, 240
End Sub

Friend Sub Build()
    MakeWindow PLAIN_CLASS, 0, 0, "", True
    mTold = False
    mWide = ToPixels(TwipsWidth): mHigh = ToPixels(TwipsHeight)
End Sub

' (VB6 gives an aligned one a Resize when its form is shown.)
Friend Sub Appear()
    If mTold Or mAlign = 0 Then Exit Sub
    mTold = True
    RaiseEvent Resize
End Sub

' As VB6 counts them: from inside its edge.
Friend Function MouseX(ByVal Pixels As Long) As Single
    MouseX = ToTwips(Pixels - 3)
End Function

Friend Function MouseY(ByVal Pixels As Long) As Single
    MouseY = ToTwips(Pixels - 3)
End Function

Friend Property Get TakesTab() As Boolean
End Property

Friend Function CanFocus() As Boolean
End Function

' (A click on it does not ask the control that has the focus.)
Friend Property Get Validates() As Boolean
End Property

Friend Property Get ColorsFollow() As Boolean
End Property

Friend Property Get MayStandFree() As Boolean
    MayStandFree = True
End Property

Friend Property Get DockedAt() As Long
    DockedAt = mAlign
End Property

Friend Property Get DockRank() As Long
    DockRank = mRank
End Property

' Its form is gone.
Friend Sub FormGone()
    CloseAll
    DropWindow
    If ByCode Then IsGone = True
End Sub

Friend Sub Vanish()
    Dim h As LongLong
    h = Handle
    CloseAll
    If OwnShown Then OwnShown = False: ShownChanged
    DropWindow
    If h <> 0 Then Win32.DestroyWindow h
    VisualAt(BoxAddress).BoxGone ObjPtr(Me)
    IsGone = True
End Sub

Private Sub CloseAll()
    On Error Resume Next
    LeaveSet
    If Not mBase Is Nothing Then mBase.Close
    Set mBase = Nothing
    mBaseIs = ""
End Sub

' ---------------------------------------------------------------- the records

Friend Function Feed() As Feed
    If mFeed Is Nothing Then Set mFeed = New Feed
    Set Feed = mFeed
End Function

Friend Function FeedFor(ByVal Member As String) As Feed
    Set FeedFor = Feed()
End Function

Friend Sub RaiseCheck(ByRef Action As Integer, ByRef Save As Integer)
    RaiseEvent Validate(Action, Save)
End Sub

Friend Sub RaiseReposition()
    RaiseEvent Reposition
End Sub

' The recordset is not this control's any more; what the others show stays.
Private Sub LeaveSet()
    Dim s As DataSet
    If mSet Is Nothing Then Exit Sub
    Set s = mSet
    Set mSet = Nothing
    Set Feed().Records = Nothing
    If Not s.Leave(ObjPtr(Me)) Then Exit Sub
    On Error Resume Next
    s.Real.Close
End Sub

Private Sub TakeSet(ByVal NewSet As DataSet)
    Set mSet = NewSet
    mSet.Join ObjPtr(Me)
    Set Feed().Records = mSet.Real
End Sub

' DAO's object that all begins with: of the version that 64-bit Windows can have.
Private Function Engine() As Object
    Dim v As Variant
    For Each v In Array("120", "140", "150", "160", "170")
        On Error Resume Next
        Set Engine = CreateObject("DAO.DBEngine." & v)
        On Error GoTo 0
        If Not Engine Is Nothing Then Exit Function
    Next
    RaiseNumber 429
End Function

' Connect without the name of Access itself, which DAO does not know: what comes after it (;PWD=...) counts.
Private Function OwnConnect() As String
    Dim s As String
    s = LCase$(LTrim$(mConnect))
    OwnConnect = mConnect
    If Strings.Left$(s, 6) <> "access" Then Exit Function
    If InStr(s, ";") = 0 Then OwnConnect = "": Exit Function
    s = Trim$(Mid$(mConnect, InStr(mConnect, ";") + 1))
    If s = "" Then OwnConnect = "" Else OwnConnect = ";" & s
End Function

Private Sub OpenBase()
    Dim e As Object, w As Object, wanted As String
    wanted = mEngineType & "|" & mCursors & "|" & mAlone & "|" & mReads & "|" & mConnect & "|" & mFile
    If wanted = mBaseIs And Not mBase Is Nothing Then Exit Sub
    If Not mBase Is Nothing Then
        On Error Resume Next
        mBase.Close
        On Error GoTo 0
        Set mBase = Nothing
    End If
    mBaseIs = ""
    If mFile = "" And OwnConnect() = "" Then Exit Sub
    Set e = Engine()
    If mEngineType = 1 Then
        Set w = e.CreateWorkspace("", "admin", "", 1)                       ' (ODBCDirect)
        w.DefaultCursorDriver = mCursors
    Else
        Set w = e.Workspaces(0)
    End If
    Set mBase = w.OpenDatabase(mFile, mAlone, mReads, OwnConnect())
    mBaseIs = wanted
End Sub

' The database if that is needed, and a new recordset.
Private Sub OpenRecords()
    Dim s As DataSet, k As Long, other As Long, rs As Object
    If Not mSet Is Nothing Then
        k = mSet.Before(10, other)
        LeaveSet
    End If
    OpenBase
    If mBase Is Nothing Or mSource = "" Then Exit Sub
    If mOptions = 0 Then
        Set rs = mBase.OpenRecordset(mSource, CInt(Choose(mType + 1, 1, 2, 4)))
    Else
        Set rs = mBase.OpenRecordset(mSource, CInt(Choose(mType + 1, 1, 2, 4)), mOptions)
    End If
    Set s = New DataSet
    s.Start rs, False
    TakeSet s
    Arrive
    If mLast = 2 Then If rs.BOF And rs.EOF Then DoMove 5
End Sub

Private Sub Arrive()
    Feed().ShowAll
    RaiseEvent Reposition
End Sub

' Its form has had Load.
Friend Sub OpenFirst()
    If mFile = "" And OwnConnect() = "" Then Exit Sub
    If Not mSet Is Nothing Then Exit Sub
    On Error GoTo Failed
    OpenRecords
    Exit Sub
Failed:
    Report Err.Number, Err.Description
End Sub

' An error while no code of the program runs: the event Error, and then a message.
Friend Sub Report(ByVal Number As Long, ByVal What As String)
    Dim n As Integer, shows As Integer
    If Number >= -32768 And Number <= 32767 Then n = Number Else n = -1
    shows = 1
    RaiseEvent Error(n, shows)
    If shows <> 0 Then MsgBox What, vbCritical, App.Title
End Sub

' Its form is about to be unloaded. False: the program does not want that.
Friend Function AskLeave() As Boolean
    Dim other As Long
    AskLeave = True
    If mSet Is Nothing Then Exit Function
    On Error GoTo Failed
    AskLeave = (mSet.Before(11, other) <> 2)
    Exit Function
Failed:
    Report Err.Number, Err.Description
End Function

' ---------------------------------------------------------------- its buttons

Private Sub DoMove(ByVal Action As Long)
    Dim other As Long, k As Long, s As DataSet
    Set s = mSet
    k = s.Before(Action, other)
    If k = 2 Then Exit Sub
    If other <> 0 Then Action = other
    s.DoAction Action
    If k = 0 Then s.After Action
End Sub

' The record before (Back) the current one, or after it, is none.
Private Function AtEdge(ByVal Back As Boolean) As Boolean
    Dim r As Object
    Set r = mSet.Real
    If r.EditMode = 2 Then AtEdge = Not Back: Exit Function
    If Back And r.BOF Or Not Back And r.EOF Then AtEdge = True: Exit Function
    If r.BOF Or r.EOF Then Exit Function
    On Error GoTo Unknown
    Set r = r.Clone
    r.Bookmark = mSet.Real.Bookmark
    If Back Then r.MovePrevious: AtEdge = r.BOF Else r.MoveNext: AtEdge = r.EOF
    r.Close
Unknown:
End Function

Private Sub Pressed(ByVal Button As Long)
    Dim what As Long, r As Object, s As DataSet
    Set s = mSet
    If s Is Nothing Then Exit Sub
    On Error GoTo Failed
    Set r = s.Real
    If r.BOF And r.EOF And r.EditMode <> 2 Then
        If Button >= 3 And mLast = 2 Then DoMove 5
        Exit Sub
    End If
    Select Case Button
    Case 1: DoMove 1
    Case 4: DoMove 4
    Case 2
        If AtEdge(True) Then If mFirst = 0 Or r.BOF Then Exit Sub
        DoMove 2
    Case 3
        If AtEdge(False) Then
            ' (a new record that was changed is saved by going on; one that was not is left)
            If r.EditMode = 2 Then
                If s.HasChanges Then DoMove IIf(mLast = 2, 5, 4)
                Exit Sub
            End If
            If mLast = 0 Then Exit Sub
            If r.EOF Then If mLast = 2 Then DoMove 5: Exit Sub Else Exit Sub
        End If
        DoMove 3
        If mLast = 2 And mSet Is s Then If r.EOF Then DoMove 5
    End Select
    Exit Sub
Failed:
    ' (the event gets the number of what went wrong, and Err stays that of the move)
    what = Err.Number
    If what = 3426 Then what = s.Reason: Err.Description = s.ReasonText
    Report what, Err.Description
End Sub

' The rectangle of button K, 0: that of the caption.
Private Sub ButtonPlace(ByVal K As Long, R() As Long)
    Dim e As Long
    e = 1 + OwnAppearance
    R(1) = e: R(3) = mHigh - e
    Select Case K
    Case 0: R(0) = e + 2 * SIDE: R(2) = mWide - e - 2 * SIDE
    Case 1, 2: R(0) = e + (K - 1) * SIDE: R(2) = R(0) + SIDE
    Case Else: R(0) = mWide - e - (5 - K) * SIDE: R(2) = R(0) + SIDE
    End Select
End Sub

Private Function ButtonAt(ByVal L As LongLong) As Long
    Dim r(0 To 3) As Long, k As Long, x As Long, y As Long
    x = PlaceIn(L, 0): y = PlaceIn(L, 16)
    For k = 4 To 1 Step -1
        ButtonPlace k, r
        If x >= r(0) And x < r(2) And y >= r(1) And y < r(3) Then ButtonAt = k: Exit Function
    Next
End Function

Private Sub DrawButton(ByVal Dc As LongLong, ByVal K As Long)
    Dim r(0 To 3) As Long, brush As LongLong, x As Long, y As Long, i As Long, l As Long, ink As Long, held As Boolean, styled As Boolean
    ButtonPlace K, r
    held = (mDown = K And mIn)
    styled = StylesOn(Handle)
    If styled Then
        Win32.FillRect Dc, VarPtr(r(0)), BackBrush()                         ' (its corners are round)
        DrawStyled Handle, Dc, "Button", 1, IIf(held, 3, 1), VarPtr(r(0))
    ElseIf held Then
        brush = Win32.CreateSolidBrush(Win32.GetSysColor(16))                ' COLOR_BTNSHADOW
        Win32.FrameRect Dc, VarPtr(r(0)), brush
        Win32.DeleteObject brush
        r(0) = r(0) + 1: r(1) = r(1) + 1: r(2) = r(2) - 1: r(3) = r(3) - 1
        i = 1
    Else
        Win32.DrawEdge Dc, VarPtr(r(0)), 5, 15 Or &H2000                      ' EDGE_RAISED, BF_RECT, BF_ADJUST
    End If
    brush = Win32.CreateSolidBrush(Win32.GetSysColor(15))                    ' COLOR_BTNFACE
    If Not styled Then Win32.FillRect Dc, VarPtr(r(0)), brush
    Win32.DeleteObject brush
    ButtonPlace K, r
    ' the triangle is 6 wide and 11 high; the outer ones have a bar of 2 beside it
    If styled Then If IsDark(Win32.GetPixel(Dc, r(0) + 3, r(1) + 3)) Then ink = vbWhite
    brush = Win32.CreateSolidBrush(ink)
    x = r(0) + Choose(K, 5, 6, 7, 5) + i: y = (r(1) + r(3)) \ 2 + i
    If K = 1 Then Block Dc, brush, x, y - 5, x + 2, y + 6: x = x + 3
    If K = 4 Then Block Dc, brush, x + 8, y - 5, x + 10, y + 6
    For l = 0 To 5
        If K <= 2 Then Block Dc, brush, x + l, y - l, x + l + 1, y + l + 1 Else Block Dc, brush, x + 5 - l, y - l, x + 6 - l, y + l + 1
    Next
    Win32.DeleteObject brush
End Sub

Private Sub Block(ByVal Dc As LongLong, ByVal Brush As LongLong, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim r(0 To 3) As Long
    r(0) = X1: r(1) = Y1: r(2) = X2: r(3) = Y2
    Win32.FillRect Dc, VarPtr(r(0)), Brush
End Sub

Private Sub PaintAll(ByVal Dc As LongLong)
    Dim r(0 To 3) As Long, k As Long, old As LongLong, brush As LongLong
    ButtonPlace 0, r
    If r(2) > r(0) Then
        Win32.FillRect Dc, VarPtr(r(0)), BackBrush()
        old = Win32.SelectObject(Dc, OwnFont.Handle())
        Win32.SetBkMode Dc, 1
        If IsOn Then Win32.SetTextColor Dc, RealColor(OwnFore) Else Win32.SetTextColor Dc, Win32.GetSysColor(17)
        r(0) = r(0) + 2
        ' DT_SINGLELINE, DT_VCENTER, DT_NOPREFIX; DT_RIGHT with DT_RTLREADING
        Win32.DrawTextW Dc, StrPtr(mCaption & ""), Len(mCaption), VarPtr(r(0)), &H824 Or IIf(RightToLeft, &H20002, 0)
        Win32.SelectObject Dc, old
    End If
    For k = 1 To 4
        DrawButton Dc, k
    Next
    r(0) = 0: r(1) = 0: r(2) = mWide: r(3) = mHigh
    If OwnAppearance = 1 And StylesOn(Handle) Then
        StyledLines Dc, r, RealColor(OwnBack), True
    ElseIf OwnAppearance = 1 Then
        Win32.DrawEdge Dc, VarPtr(r(0)), 10, 15                              ' EDGE_SUNKEN
    Else
        brush = Win32.CreateSolidBrush(Win32.GetSysColor(6))
        Win32.FrameRect Dc, VarPtr(r(0)), brush
        Win32.DeleteObject brush
    End If
End Sub

Friend Sub LooksChanged()
    If Handle <> 0 Then Win32.InvalidateRect Handle, 0, 0
End Sub

Friend Sub AppearanceChanged()
    LooksChanged
End Sub

Friend Sub EnabledChanged()
    If Handle = 0 Then Exit Sub
    Win32.EnableWindow Handle, -CLng(IsOn)
    LooksChanged
End Sub

Private Sub PaintIt()
    Dim ps(0 To 8) As LongLong, dc As LongLong
    dc = Win32.BeginPaint(Handle, VarPtr(ps(0)))
    PaintAll dc
    Win32.EndPaint Handle, VarPtr(ps(0))
End Sub

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim k As Long, inside As Boolean
    If FormOf() Is Nothing Then Exit Function
    Select Case Msg
    Case 5                                         ' WM_SIZE
        k = mWide
        If (L And 65535) = mWide And (L \ 65536 And 65535) = mHigh Then Exit Function
        mWide = L And 65535: mHigh = L \ 65536 And 65535
        LooksChanged
        If Not FormOf().IsMaking Then RaiseEvent Resize
    Case 15                                        ' WM_PAINT
        PaintIt
        OnMessage = True
    Case 20                                        ' WM_ERASEBKGND
        Result = 1
        OnMessage = True
    Case 513, 515                                  ' WM_LBUTTONDOWN, WM_LBUTTONDBLCLK
        OnMessage = NativeMessage(513, W, L, Result)
        If OnMessage Then Exit Function
        mDown = ButtonAt(L): mIn = (mDown <> 0)
        Win32.SetCapture Handle
        If mIn Then LooksChanged
        OnMessage = True
    Case 512                                       ' WM_MOUSEMOVE
        If mDown <> 0 Then
            inside = (ButtonAt(L) = mDown)
            If inside <> mIn Then mIn = inside: LooksChanged
        End If
        OnMessage = NativeMessage(Msg, W, L, Result)
    Case 514                                       ' WM_LBUTTONUP
        If mIn Then k = mDown
        If mDown <> 0 Then mDown = 0: LooksChanged
        If Win32.GetCapture() = Handle Then Win32.ReleaseCapture
        OnMessage = NativeMessage(Msg, W, L, Result)
        If Handle <> 0 And k <> 0 Then Pressed k
        OnMessage = True
    Case 533                                       ' WM_CAPTURECHANGED
        If mDown <> 0 And L <> Handle Then mDown = 0: LooksChanged
        OnMessage = NativeMessage(Msg, W, L, Result)
    Case Else
        OnMessage = NativeMessage(Msg, W, L, Result)
    End Select
End Function

' ---------------------------------------------------------------- the members

Public Property Get [_Default]() As String
Attribute [_Default].VB_UserMemId = 0
    [_Default] = Caption
End Property

Public Property Let [_Default](ByVal NewCaption As String)
    Caption = NewCaption
End Property

Public Property Get Caption() As String
    Ready
    Caption = mCaption
End Property

Public Property Let Caption(ByVal NewCaption As String)
    Ready
    mCaption = NewCaption
    LooksChanged
End Property

Public Property Get Align() As Integer
    Ready
    Align = mAlign
End Property

Public Property Let Align(ByVal NewAlign As Integer)
    Ready
    If NewAlign < 0 Or NewAlign > 4 Then RaiseNumber 380
    If NewAlign = 0 And BoxAddress = FormAddress Then If FormObject(FormAddress).AlignsAll Then Exit Property
    If NewAlign <> mAlign And NewAlign <> 0 Then mRank = FormObject(FormAddress).NextDock()
    mAlign = NewAlign
    If Not IsRaw Then FormOf().DockAll
End Property

' What the button for the record before does on the first one: 0 nothing, 1 it leaves BOF True.
Public Property Get BOFAction() As Integer
    Ready
    BOFAction = mFirst
End Property

Public Property Let BOFAction(ByVal NewAction As Integer)
    Ready
    If NewAction < 0 Or NewAction > 1 Then RaiseNumber 380
    mFirst = NewAction
End Property

' And the one for the next record on the last: 2 begins a new one.
Public Property Get EOFAction() As Integer
    Ready
    EOFAction = mLast
End Property

Public Property Let EOFAction(ByVal NewAction As Integer)
    Ready
    If NewAction < 0 Or NewAction > 2 Then RaiseNumber 380
    mLast = NewAction
End Property

Public Property Get Connect() As String
    Ready
    Connect = mConnect
End Property

Public Property Let Connect(ByVal NewConnect As String)
    Ready
    mConnect = NewConnect
End Property

Public Property Get DatabaseName() As String
    Ready
    DatabaseName = mFile
End Property

Public Property Let DatabaseName(ByVal NewName As String)
    Ready
    mFile = NewName
End Property

Public Property Get RecordSource() As String
    Ready
    RecordSource = mSource
End Property

Public Property Let RecordSource(ByVal NewSource As String)
    Ready
    mSource = NewSource
End Property

Public Property Get RecordsetType() As Integer
    Ready
    RecordsetType = mType
End Property

Public Property Let RecordsetType(ByVal NewType As Integer)
    Ready
    If NewType < 0 Or NewType > 2 Then RaiseNumber 380
    mType = NewType
End Property

Public Property Get Options() As Long
    Ready
    Options = mOptions
End Property

Public Property Let Options(ByVal NewOptions As Long)
    Ready
    mOptions = NewOptions
End Property

Public Property Get Exclusive() As Boolean
    Ready
    Exclusive = mAlone
End Property

Public Property Let Exclusive(ByVal NewValue As Boolean)
    Ready
    mAlone = NewValue
End Property

Public Property Get ReadOnly() As Boolean
    Ready
    ReadOnly = mReads
End Property

Public Property Let ReadOnly(ByVal NewValue As Boolean)
    Ready
    mReads = NewValue
End Property

Public Property Get DefaultType() As Integer
    Ready
    DefaultType = mEngineType
End Property

Public Property Let DefaultType(ByVal NewType As Integer)
    Ready
    If NewType < 1 Or NewType > 2 Then RaiseNumber 380
    mEngineType = NewType
End Property

Public Property Get DefaultCursorType() As Integer
    Ready
    DefaultCursorType = mCursors
End Property

Public Property Let DefaultCursorType(ByVal NewType As Integer)
    Ready
    If NewType < 0 Or NewType > 2 Then RaiseNumber 380
    mCursors = NewType
End Property

Public Property Get EditMode() As Integer
    Ready
    If Not mSet Is Nothing Then EditMode = mSet.Mode
End Property

Public Property Get Database() As Object
    Ready
    Set Database = mBase
    If mBase Is Nothing And Not mSet Is Nothing Then Set Database = mSet.Real.Parent
End Property

Public Property Get Recordset() As Object
    Ready
    If Not mSet Is Nothing Then Set Recordset = mSet.Face()
End Property

' One that the program made. Error 13: it is none of DAO's.
Public Property Set Recordset(ByVal NewSet As Object)
    Dim s As DataSet, k As Long, other As Long, was As String
    Ready
    If Not NewSet Is Nothing Then
        Set s = SetBehind(NewSet)
        If s Is Nothing Then
            On Error GoTo Wrong
            If NewSet.Updatable Then was = NewSet.Name
            On Error GoTo 0
        End If
    End If
    If Not mSet Is Nothing Then
        k = mSet.Before(10, other)
        LeaveSet
    End If
    If NewSet Is Nothing Then Exit Property
    If s Is Nothing Then
        Set s = New DataSet
        s.Start NewSet, True
    End If
    TakeSet s
    mSource = s.Real.Name
    Arrive
    Exit Property
Wrong:
    RaiseNumber 13
End Property

' The records anew. (An error is the program's here.)
Public Sub Refresh()
    Ready
    OpenRecords
End Sub

' The controls show what the record has, whatever was changed in them.
Public Sub UpdateControls()
    Ready
    If mSet Is Nothing Then RaiseNumber 91
    Feed().ShowAll
End Sub

' What was changed in them is saved, without Validate.
Public Sub UpdateRecord()
    Ready
    If mSet Is Nothing Then RaiseNumber 91
    mSet.Save
End Sub
