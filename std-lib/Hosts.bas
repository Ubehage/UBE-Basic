Attribute VB_Name = "Hosts"
' The form's side of ActiveX controls (compiler/DESIGN.md "Hosting ActiveX controls"): the interfaces of OLE that a control calls. What they do is
' in the control's HostControl. For each control there is one block of memory: +0 its count, +8 the address of the HostControl (0 when that has let
' the control go), and from +16 on for each interface 16 bytes: the address of its table and its number here. So its IUnknown is always the same.
Option Explicit

Private Const E_NOTIMPL As Long = &H80004001
Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_POINTER As Long = &H80004003
Private Const E_FAIL As Long = &H80004005
Private Const E_INVALIDARG As Long = &H80070057
Private Const DISP_E_MEMBERNOTFOUND As Long = &H80020003
Private Const TAIL As LongLong = &H46000000000000C0^
Private Const CP_TAIL As LongLong = &H071D3400AA009CB6^

Private SiteTable(0 To 8) As LongLong       ' 0: IOleClientSite
Private ControlTable(0 To 9) As LongLong    ' 1: IOleControlSite
Private PlaceTable(0 To 30) As LongLong     ' 2: IOleInPlaceSite, IOleInPlaceSiteEx, IOleInPlaceSiteWindowless
Private FrameTable(0 To 14) As LongLong     ' 3: IOleInPlaceFrame
Private AmbientTable(0 To 6) As LongLong    ' 4: IDispatch with the ambient properties
Private BagTable(0 To 4) As LongLong
Private TellTable(0 To 6) As LongLong
Private PerFormThread mHere As Boolean      ' this thread is ready for them
Public ShapeCode As Long                    ' the message with which a control tells the shape of its window

' TypeName of a control that the compiler did not know (Controls.Add): that of its class.
Public Function TypeNameOf(ByVal This As LongLong, ByVal Text As LongLong) As Long
    Dim h As HostControl, s As String
    MemLongLong(VarPtr(h)) = This                                           ' borrowed
    s = h.ClassText()
    MemLongLong(Text) = MemLongLong(VarPtr(s))                              ' (an empty String until now)
    MemLongLong(VarPtr(s)) = 0
    MemLongLong(VarPtr(h)) = 0
End Function

' From the first control on.
Public Sub HostsReady()
    Dim t As LongLong, k As Long
    If ProjectCarried Then
        ' (each thread tells OLE of itself; that two may write the same into the tables at once does no harm)
        If mHere Then Exit Sub
        mHere = True
    Else
        If SiteTable(0) <> 0 Then Exit Sub
    End If
    ShapeCode = Win32.RegisterWindowMessageW(StrPtr("UbeShape"))
    OleWindows
    LooksReady
    For k = 0 To 4
        t = TableAt(k)
        MemLongLong(t) = AddressOf SiQuery: MemLongLong(t + 8) = AddressOf SiAddRef: MemLongLong(t + 16) = AddressOf SiRelease
    Next
    SiteTable(3) = AddressOf HoFine: SiteTable(4) = AddressOf HoNo3: SiteTable(5) = AddressOf SiContainer: SiteTable(6) = AddressOf HoFine
    SiteTable(7) = AddressOf HoFine1: SiteTable(8) = AddressOf HoNo
    ControlTable(3) = AddressOf HoFine: ControlTable(4) = AddressOf HoFine1: ControlTable(5) = AddressOf CtExtender: ControlTable(6) = AddressOf CtPlace
    ControlTable(7) = AddressOf CtKey: ControlTable(8) = AddressOf CtFocus: ControlTable(9) = AddressOf HoNo
    PlaceTable(3) = AddressOf PlWindow: PlaceTable(4) = AddressOf HoNo1: PlaceTable(5) = AddressOf HoFine: PlaceTable(6) = AddressOf PlIn
    PlaceTable(7) = AddressOf PlActive: PlaceTable(8) = AddressOf PlContext: PlaceTable(9) = AddressOf HoNo1: PlaceTable(10) = AddressOf HoFine1
    PlaceTable(11) = AddressOf PlOut: PlaceTable(12) = AddressOf HoNo: PlaceTable(13) = AddressOf HoNo: PlaceTable(14) = AddressOf PlRect
    PlaceTable(15) = AddressOf PlInEx: PlaceTable(16) = AddressOf PlOutEx: PlaceTable(17) = AddressOf PlMayAct: PlaceTable(18) = AddressOf HoFine
    PlaceTable(19) = AddressOf PlHasMouse: PlaceTable(20) = AddressOf PlTakeMouse: PlaceTable(21) = AddressOf PlHasFocus
    PlaceTable(22) = AddressOf PlTakeFocus: PlaceTable(23) = AddressOf PlDc: PlaceTable(24) = AddressOf PlDcDone: PlaceTable(25) = AddressOf PlStale
    PlaceTable(26) = AddressOf PlStaleRegion: PlaceTable(27) = AddressOf PlScroll: PlaceTable(28) = AddressOf HoFine1: PlaceTable(29) = AddressOf PlDefault
    PlaceTable(30) = AddressOf PlPixels
    FrameTable(3) = AddressOf FrWindow: FrameTable(4) = AddressOf HoNo1: FrameTable(5) = AddressOf HoNo1: FrameTable(6) = AddressOf HoNo1
    FrameTable(7) = AddressOf HoFine1: FrameTable(8) = AddressOf FrActive: FrameTable(9) = AddressOf HoNo2: FrameTable(10) = AddressOf HoFine3
    FrameTable(11) = AddressOf HoFine1: FrameTable(12) = AddressOf HoFine1: FrameTable(13) = AddressOf HoFine1: FrameTable(14) = AddressOf HoFalse2
    AmbientTable(3) = AddressOf ComInfoCount: AmbientTable(4) = AddressOf ComInfo: AmbientTable(5) = AddressOf AmIds: AmbientTable(6) = AddressOf AmInvoke
    BagTable(0) = AddressOf BaQuery: BagTable(1) = AddressOf FaceAddRef: BagTable(2) = AddressOf FaceRelease
    BagTable(3) = AddressOf BaRead: BagTable(4) = AddressOf BaWrite
    TellTable(0) = AddressOf TeQuery: TellTable(1) = AddressOf EnumAddRef: TellTable(2) = AddressOf TeRelease
    TellTable(3) = AddressOf ComInfoCount: TellTable(4) = AddressOf ComInfo: TellTable(5) = AddressOf AmIds: TellTable(6) = AddressOf TeInvoke
    HostProc = AddressOf HostKey
    HostInside = AddressOf InsideOfHost
    HostFace = AddressOf FaceOfHost
    HostTells = AddressOf TeTell
End Sub

Private Function TableAt(ByVal K As Long) As LongLong
    TableAt = Choose(K + 1, VarPtr(SiteTable(0)), VarPtr(ControlTable(0)), VarPtr(PlaceTable(0)), VarPtr(FrameTable(0)), VarPtr(AmbientTable(0)))
End Function

' The 16 bytes of the GUID that Text writes, at Out.
Public Sub GuidOf(ByVal Text As String, ByVal Out As LongLong)
    Dim k As Long, s As String
    If Left$(Text, 1) = "{" Then Text = Mid$(Text, 2)
    MemLong(Out) = CLng("&H" & Left$(Text, 8))
    MemInteger(Out + 4) = CInt("&H" & Mid$(Text, 10, 4))
    MemInteger(Out + 6) = CInt("&H" & Mid$(Text, 15, 4))
    s = Mid$(Text, 20, 4) & Mid$(Text, 25, 12)
    For k = 0 To 7
        MemByte(Out + 8 + k) = CByte("&H" & Mid$(s, 2 * k + 1, 2))
    Next
End Sub

Public Function GuidText(ByVal Id As LongLong) As String
    Dim k As Long
    GuidText = "{" & Right$("0000000" & Hex$(MemLong(Id)), 8) & "-" & Right$("000" & Hex$(MemInteger(Id + 4)), 4) & "-" & _
        Right$("000" & Hex$(MemInteger(Id + 6)), 4) & "-"
    For k = 8 To 15
        GuidText = GuidText & Right$("0" & Hex$(MemByte(Id + k)), 2)
        If k = 9 Then GuidText = GuidText & "-"
    Next
    GuidText = GuidText & "}"
End Function

' Hundredths of a millimeter and pixels.
Public Function ToMetric(ByVal Pixels As Long) As Long
    ToMetric = Int(Pixels * 2540# / ScreenDpi() + 0.5)
End Function

Public Function FromMetric(ByVal Size As Long) As Long
    FromMetric = Int(Size * CDbl(ScreenDpi()) / 2540 + 0.5)
End Function

Private Function ObjectAt(ByVal At As LongLong) As Object
    If At = 0 Then Exit Function
    ObjAddRef At
    MemLongLong(VarPtr(ObjectAt)) = At
End Function

' ---------------------------------------------------------------- what the others in std-lib ask

' The HostControl whose control has the window at hWnd, or Nothing.
Private Function HostAround(ByVal hWnd As LongLong) As HostControl
    Dim v As Visual, h As LongLong
    h = hWnd
    Do While h <> 0
        Set v = VisualOf(h)
        If Not v Is Nothing Then
            If TypeOf v Is HostControl Then
                Set HostAround = v
                If h = hWnd Then If Not HostAround.IsBareIn Then Set HostAround = Nothing
            End If
            Exit Function
        End If
        h = Win32.GetParent(h)
    Loop
End Function

' A message of the keyboard is about to go to a window. 1: a control has had it. Else the form treats it as if it went to the window that
' the place Window gets. Msg 0: a message is done, and the focus may be in a control now that does not tell.
Public Function HostKey(ByVal Msg As LongLong, ByVal Window As LongLong) As Long
    Dim c As HostControl
    If Msg = 0 Then
        Set c = HostAround(Win32.GetFocus())
        If Not c Is Nothing Then c.FocusIn
        Exit Function
    End If
    If MemLong(Msg + 8) < 256 Or MemLong(Msg + 8) > 264 Then Exit Function
    Set c = HostAround(MemLongLong(Msg))
    If c Is Nothing Then Exit Function
    If c.TakesKey(Msg) Then HostKey = 1 Else MemLongLong(Window) = c.Handle
End Function

' Out gets the control of the object that starts at At, borrowed; 0 when that is no HostControl. In a program with threads it is counted, and what this thread may
' use of a control that lives on the windows' thread.
Public Function InsideOfHost(ByVal At As LongLong, ByVal Out As LongLong) As Long
    Dim o As Object, c As HostControl
    Set o = ObjectAt(At)
    If Not TypeOf o Is HostControl Then Exit Function
    Set c = o
    If ProjectCarried Then
        Set o = c.Object
        MemLongLong(Out) = ObjPtr(o)
        ObjAddRef MemLongLong(Out)
        Exit Function
    End If
    MemLongLong(Out) = c.FarObject
End Function

' Another program asks a HostControl for an interface that only its control has.
Public Function FaceOfHost(ByVal At As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim o As Object, c As HostControl
    FaceOfHost = E_NOINTERFACE
    Set o = ObjectAt(At)
    If Not TypeOf o Is HostControl Then Exit Function
    Set c = o
    MemLongLong(Out) = c.FarFace(Iid)
    If MemLongLong(Out) <> 0 Then FaceOfHost = 0
End Function

' ---------------------------------------------------------------- the site

Public Function SiteNew(ByVal Host As LongLong) As LongLong
    Dim p As LongLong, k As Long
    p = MemAlloc(96)
    MemLongLong(p) = 1
    MemLongLong(p + 8) = Host
    For k = 0 To 4
        MemLongLong(p + 16 + 16 * k) = TableAt(k)
        MemLongLong(p + 24 + 16 * k) = k
    Next
    SiteNew = p + 16
End Function

Public Sub SiteEnd(ByVal Site As LongLong)
    Dim k As Long
    If Site = 0 Then Exit Sub
    MemLongLong(Site - 8) = 0
    k = SiRelease(Site)
End Sub

Private Function BlockOf(ByVal This As LongLong) As LongLong
    BlockOf = This - 16 - 16 * MemLongLong(This + 8)
End Function

' The HostControl, or Nothing when that has let go.
Private Function Mine(ByVal This As LongLong) As HostControl
    Set Mine = ObjectAt(MemLongLong(BlockOf(This) + 8))
End Function

Public Function SiAddRef(ByVal This As LongLong) As Long
    SiAddRef = AtomicAdd(MemLongLong(BlockOf(This)), 1)
End Function

Public Function SiRelease(ByVal This As LongLong) As Long
    Dim p As LongLong
    p = BlockOf(This)
    SiRelease = AtomicAdd(MemLongLong(p), -1)
    If SiRelease = 0 Then MemFree p
End Function

Public Function SiQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim k As Long, lo As LongLong
    If Out = 0 Then SiQuery = E_POINTER: Exit Function
    MemLongLong(Out) = 0
    lo = MemLongLong(Iid)
    k = -1
    Select Case MemLongLong(Iid + 8)
    Case TAIL
        Select Case lo
        Case 0, &H118: k = 0
        Case &H114, &H119: k = 2
        Case &H115, &H116: k = 3
        Case &H20400: k = 4
        End Select
    Case CP_TAIL: If lo = &H101ABAB4B196B289^ Then k = 1
    Case &HD8D64C00AA0070B6^: If lo = &H11CF34249C2CAD80^ Or lo = &H11CF3424922EADA0^ Then k = 2
    End Select
    If k < 0 Then SiQuery = E_NOINTERFACE: Exit Function
    MemLongLong(Out) = BlockOf(This) + 16 + 16 * k
    k = SiAddRef(This)
End Function

' ---- what is not there, and what always goes well, by the number of arguments

Public Function HoNo(ByVal This As LongLong) As Long
    HoNo = E_NOTIMPL
End Function

Public Function HoNo1(ByVal This As LongLong, ByVal A As LongLong) As Long
    HoNo1 = E_NOTIMPL
End Function

Public Function HoNo2(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    HoNo2 = E_NOTIMPL
End Function

Public Function HoNo3(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    HoNo3 = E_NOTIMPL
End Function

Public Function HoFine(ByVal This As LongLong) As Long
End Function

Public Function HoFine1(ByVal This As LongLong, ByVal A As LongLong) As Long
End Function

Public Function HoFine3(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
End Function

Public Function HoFalse2(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    HoFalse2 = 1
End Function

Public Function SiContainer(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    SiContainer = E_NOINTERFACE
End Function

' ---- IOleControlSite

Public Function CtExtender(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim c As HostControl, p As LongLong
    MemLongLong(Out) = 0
    Set c = Mine(This)
    If c Is Nothing Then CtExtender = E_FAIL: Exit Function
    p = ObjPtr(c)
    ObjAddRef p
    MemLongLong(Out) = p
End Function

' A place or a size: between hundredths of a millimeter (whole numbers) and twips (Singles).
Public Function CtPlace(ByVal This As LongLong, ByVal Metric As LongLong, ByVal Units As LongLong, ByVal How As Long) As Long
    Dim k As Long, v As Single
    For k = 0 To 4 Step 4
        If (How And 4) <> 0 Then
            v = MemLong(Metric + k) * 1440# / 2540
            MemCopy Units + k, VarPtr(v), 4
        Else
            MemCopy VarPtr(v), Units + k, 4
            MemLong(Metric + k) = CLng(v * 2540# / 1440)
        End If
    Next
End Function

' The control has no use for a key: 0 when the form had.
Public Function CtKey(ByVal This As LongLong, ByVal Msg As LongLong, ByVal Shifts As Long) As Long
    Dim c As HostControl, f As Form, done As Boolean
    CtKey = 1
    Set c = Mine(This)
    If c Is Nothing Then Exit Function
    If MemLong(Msg + 8) <> 256 Then Exit Function
    Set f = c.FormOf()
    If f Is Nothing Then Exit Function
    On Error GoTo Failed
    Select Case MemLongLong(Msg + 16)
    Case 9: If (Shifts And 2) = 0 Then done = f.MoveFocus(c, (Shifts And 1) <> 0)
    Case 13: done = f.EnterKey(c)
    Case 27: done = f.EscKey()
    End Select
    If done Then CtKey = 0
    Exit Function
Failed:
    ErrClear
End Function

Public Function CtFocus(ByVal This As LongLong, ByVal Has As Long) As Long
    Dim c As HostControl
    Set c = Mine(This)
    If Has <> 0 And Not c Is Nothing Then c.FocusIn
End Function

' ---- IOleInPlaceSite

Public Function PlWindow(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim c As HostControl
    MemLongLong(Out) = 0
    Set c = Mine(This)
    If Not c Is Nothing Then MemLongLong(Out) = c.Handle
    If MemLongLong(Out) = 0 Then PlWindow = E_FAIL
End Function

Public Function PlIn(ByVal This As LongLong) As Long
    Dim c As HostControl
    Set c = Mine(This)
    If Not c Is Nothing Then c.NowInPlace True
End Function

Public Function PlOut(ByVal This As LongLong) As Long
    Dim c As HostControl
    Set c = Mine(This)
    If Not c Is Nothing Then c.NowInPlace False
End Function

Public Function PlActive(ByVal This As LongLong) As Long
    Dim c As HostControl, h As LongLong
    Set c = Mine(This)
    If c Is Nothing Then Exit Function
    h = Win32.GetFocus()
    If h = c.Handle Or c.Holds1(h) Then c.FocusIn
End Function

Public Function PlContext(ByVal This As LongLong, ByVal Frame As LongLong, ByVal Doc As LongLong, ByVal Place As LongLong, ByVal Clip As LongLong, _
    ByVal Info As LongLong) As Long
    Dim c As HostControl, p As LongLong, k As Long
    Set c = Mine(This)
    If c Is Nothing Then PlContext = E_FAIL: Exit Function
    p = BlockOf(This) + 16 + 48
    k = SiAddRef(p)
    MemLongLong(Frame) = p
    MemLongLong(Doc) = 0
    For k = 0 To 1
        p = Choose(k + 1, Place, Clip)
        MemLongLong(p) = 0
        MemLong(p + 8) = ToPixels(c.TwipsWidth): MemLong(p + 12) = ToPixels(c.TwipsHeight)
    Next
    MemLong(Info + 4) = 0
    MemLongLong(Info + 8) = FrameOf(c)
    MemLongLong(Info + 16) = 0
    MemLong(Info + 24) = 0
End Function

Private Function FrameOf(ByVal C As HostControl) As LongLong
    Dim f As Form
    Set f = C.FormOf()
    If Not f Is Nothing Then FrameOf = f.RealForm().Handle
End Function

Public Function PlRect(ByVal This As LongLong, ByVal R As LongLong) As Long
    Dim c As HostControl
    Set c = Mine(This)
    If c Is Nothing Or R = 0 Then PlRect = E_FAIL: Exit Function
    On Error GoTo Failed
    c.WantsPlace R
    Exit Function
Failed:
    ErrClear
    PlRect = E_FAIL
End Function

' ---- IOleInPlaceSiteEx and IOleInPlaceSiteWindowless: a control without a window of its own draws in that of its HostControl

Public Function PlInEx(ByVal This As LongLong, ByVal Keeps As LongLong, ByVal Flags As Long) As Long
    Dim c As HostControl
    If Keeps <> 0 Then MemLong(Keeps) = 0
    Set c = Mine(This)
    If Not c Is Nothing Then c.NowInPlace True, (Flags And 1) <> 0         ' ACTIVATE_WINDOWLESS
End Function

Public Function PlOutEx(ByVal This As LongLong, ByVal Keeps As Long) As Long
    PlOutEx = PlOut(This)
End Function

Public Function PlMayAct(ByVal This As LongLong) As Long
    Dim c As HostControl
    Set c = Mine(This)
    PlMayAct = 1
    If Not c Is Nothing Then If c.CanFocus() Then PlMayAct = 0
End Function

Public Function PlHasMouse(ByVal This As LongLong) As Long
    Dim c As HostControl
    Set c = Mine(This)
    PlHasMouse = 1
    If Not c Is Nothing Then If c.Handle <> 0 And Win32.GetCapture() = c.Handle Then PlHasMouse = 0
End Function

Public Function PlTakeMouse(ByVal This As LongLong, ByVal Wanted As Long) As Long
    Dim c As HostControl
    Set c = Mine(This)
    PlTakeMouse = 1
    If c Is Nothing Then Exit Function
    If c.Handle = 0 Then Exit Function
    PlTakeMouse = 0
    If Wanted <> 0 Then
        Win32.SetCapture c.Handle
    ElseIf Win32.GetCapture() = c.Handle Then
        Win32.ReleaseCapture
    End If
End Function

Public Function PlHasFocus(ByVal This As LongLong) As Long
    Dim c As HostControl
    Set c = Mine(This)
    PlHasFocus = 1
    If Not c Is Nothing Then If c.Handle <> 0 And Win32.GetFocus() = c.Handle Then PlHasFocus = 0
End Function

Public Function PlTakeFocus(ByVal This As LongLong, ByVal Wanted As Long) As Long
    Dim c As HostControl
    Set c = Mine(This)
    If c Is Nothing Then PlTakeFocus = 1 Else c.WantsFocus Wanted <> 0
End Function

Public Function PlDc(ByVal This As LongLong, ByVal R As LongLong, ByVal Flags As Long, ByVal Out As LongLong) As Long
    Dim c As HostControl, dc As LongLong
    If Out = 0 Then PlDc = E_POINTER: Exit Function
    MemLongLong(Out) = 0
    Set c = Mine(This)
    PlDc = E_FAIL
    If c Is Nothing Then Exit Function
    If c.Handle = 0 Then Exit Function
    dc = Win32.GetDC(c.Handle)
    If R <> 0 Then Win32.IntersectClipRect dc, MemLong(R), MemLong(R + 4), MemLong(R + 8), MemLong(R + 12)
    MemLongLong(Out) = dc
    PlDc = 0
End Function

Public Function PlDcDone(ByVal This As LongLong, ByVal Dc As LongLong) As Long
    Dim c As HostControl
    Set c = Mine(This)
    If Not c Is Nothing Then Win32.ReleaseDC c.Handle, Dc
End Function

Public Function PlStale(ByVal This As LongLong, ByVal R As LongLong, ByVal Erases As Long) As Long
    Dim c As HostControl
    Set c = Mine(This)
    If Not c Is Nothing Then c.Stale R
End Function

Public Function PlStaleRegion(ByVal This As LongLong, ByVal Region As LongLong, ByVal Erases As Long) As Long
    PlStaleRegion = PlStale(This, 0, Erases)
End Function

Public Function PlScroll(ByVal This As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Area As LongLong, ByVal Clip As LongLong) As Long
    PlScroll = PlStale(This, 0, 0)
End Function

' What the window does with a message by itself. WM_PAINT: what is to be painted is painted now.
Public Function PlDefault(ByVal This As LongLong, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong, ByVal Out As LongLong) As Long
    Dim c As HostControl, r As LongLong
    Set c = Mine(This)
    PlDefault = 1
    If c Is Nothing Then Exit Function
    If c.Handle = 0 Then Exit Function
    Select Case Msg
    Case 15: c.UpdateNow
    Case 32, 83, 123, 256 To 265, 269 To 271: r = Win32.DefWindowProcW(c.Handle, Msg, W, L)
    Case Else: Exit Function
    End Select
    If Out <> 0 Then MemLongLong(Out) = r
    PlDefault = 0
End Function

' Not one of OLE's: see Carrier.Bare, BareFetch.
Public Function PlPixels(ByVal This As LongLong, ByVal Bits As LongLong, ByVal R As LongLong, ByVal Puts As Long) As Long
    Dim c As HostControl
    Set c = Mine(This)
    If c Is Nothing Then PlPixels = E_FAIL Else If c.Handle <> 0 Then c.Pixels Bits, R, Puts <> 0
End Function

' ---- IOleInPlaceFrame

Public Function FrWindow(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim c As HostControl
    MemLongLong(Out) = 0
    Set c = Mine(This)
    If Not c Is Nothing Then MemLongLong(Out) = FrameOf(c)
    If MemLongLong(Out) = 0 Then FrWindow = E_FAIL
End Function

Public Function FrActive(ByVal This As LongLong, ByVal Active As LongLong, ByVal Name As LongLong) As Long
    Dim c As HostControl
    Set c = Mine(This)
    If Not c Is Nothing Then c.TakeActive Active
End Function

' ---- the ambient properties

Public Function AmIds(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Names As LongLong, ByVal Count As Long, ByVal Lcid As Long, _
    ByVal Ids As LongLong) As Long
    Dim k As Long
    For k = 0 To Count - 1: MemLong(Ids + 4 * k) = -1: Next
    AmIds = &H80020006
End Function

Public Function AmInvoke(ByVal This As LongLong, ByVal Id As Long, ByVal Iid As LongLong, ByVal Lcid As Long, ByVal Flags As Long, _
    ByVal Params As LongLong, ByVal Result As LongLong, ByVal Trouble1 As LongLong, ByVal WrongAt As LongLong) As Long
    Dim c As HostControl, v As Variant
    AmInvoke = DISP_E_MEMBERNOTFOUND
    Set c = Mine(This)
    If c Is Nothing Or (Flags And 2) = 0 Then Exit Function
    On Error GoTo Failed
    If Not c.Ambient(Id, v) Then Exit Function
    AmInvoke = 0
    If Result = 0 Then Exit Function
    MemZero Result, 24
    ValueOut Result, VarPtr(v)
    Exit Function
Failed:
    ErrClear
End Function

' ---------------------------------------------------------------- IPropertyBag, over the PropertyBag of what the .frm says

Public Function BagNew(ByVal Bag As PropertyBag) As LongLong
    BagNew = FaceNew(ObjPtr(Bag), 0, VarPtr(BagTable(0)))
End Function

Public Function BaQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim k As Long
    If (MemLongLong(Iid) = 0 And MemLongLong(Iid + 8) = TAIL) Or (MemLongLong(Iid) = &H11CE42CB55272A00^ And MemLongLong(Iid + 8) = &H51B84B00AA003581^) Then
        k = FaceAddRef(This)
        MemLongLong(Out) = This
    Else
        MemLongLong(Out) = 0
        BaQuery = E_NOINTERFACE
    End If
End Function

' The VARIANT at Out says which type is wanted (0: any), and may have an object that is to be filled.
Public Function BaRead(ByVal This As LongLong, ByVal Name As LongLong, ByVal Out As LongLong, ByVal Log As LongLong) As Long
    Dim b As PropertyBag, v As Variant, wanted As Long, p As LongLong
    If Name = 0 Or Out = 0 Then BaRead = E_POINTER: Exit Function
    BaRead = E_INVALIDARG
    On Error GoTo Failed
    Set b = ObjectAt(MemLongLong(This + 16))
    If Not b.Raw(ComWide(Name), v) Then Exit Function
    wanted = MemInteger(Out) And 65535
    If IsObject(v) Then
        If v Is Nothing Then Exit Function
        If TypeOf v Is PropertyBag Then
            If wanted = 9 Or wanted = 13 Then p = MemLongLong(Out + 8)
            If p <> 0 Then BaRead = Fill(p, v): Exit Function
            p = NewFilled(v)
            If p = 0 Then Exit Function
            MemZero Out, 24
            MemInteger(Out) = 13
            If wanted = 9 Then MemInteger(Out) = 9: p = AsDispatch(p)
            MemLongLong(Out + 8) = p
            BaRead = 0
            Exit Function
        End If
    Else
        Select Case wanted
        Case 2, 18: v = CInt(v)
        Case 3, 19, 22, 23: v = CLng(v)
        Case 4: v = CSng(v)
        Case 5: v = CDbl(v)
        Case 6: v = CCur(v)
        Case 7: v = CDate(v)
        Case 8: v = CStr(v)
        Case 11: v = CBool(v)
        Case 16, 17: v = CByte(CLng(v) And 255)
        Case 20, 21: v = CLngLng(v)
        End Select
    End If
    ValueDrop Out
    MemZero Out, 24
    ValueOut Out, VarPtr(v)
    ' (numbers of the same size)
    If wanted = 18 Or wanted = 19 Or wanted = 22 Or wanted = 23 Or wanted = 16 Or wanted = 21 Then MemInteger(Out) = wanted
    BaRead = 0
    Exit Function
Failed:
    ErrClear
End Function

' The control saves itself: only a LiveBag (HostControl.WriteInto) takes that.
Public Function BaWrite(ByVal This As LongLong, ByVal Name As LongLong, ByVal At As LongLong) As Long
    Dim b As PropertyBag, v As Variant
    If Name = 0 Or At = 0 Then BaWrite = E_POINTER: Exit Function
    BaWrite = E_FAIL
    On Error GoTo Failed
    Set b = ObjectAt(MemLongLong(This + 16))
    If Not TypeOf b Is LiveBag Then BaWrite = E_NOTIMPL: Exit Function
    ValueIn VarPtr(v), At
    b.WriteProperty ComWide(Name), v
    BaWrite = 0
    Exit Function
Failed:
    ErrClear
End Function

Private Function AsDispatch(ByVal P As LongLong) As LongLong
    Dim g As Guid
    g.Lo = &H20400^: g.Hi = TAIL
    AsDispatch = SysComQuery(P, VarPtr(g))
    ObjRelease P
End Function

' The object at P reads the properties in Bag.
Private Function Fill(ByVal P As LongLong, ByVal Bag As PropertyBag) As Long
    Dim g As Guid, q As LongLong, b As LongLong
    g.Lo = &H11CE42CB37D84F60^: g.Hi = &H51B84B00AA003581^
    q = SysComQuery(P, VarPtr(g))
    If q = 0 Then Fill = E_NOINTERFACE: Exit Function
    b = BagNew(Bag)
    Fill = ComCall(q, 5, b, 0)
    ObjRelease b
    ObjRelease q
End Function

Private Function NewFilled(ByVal Bag As PropertyBag) As LongLong
    Dim id As Guid, hr As Long
    GuidOf Bag.IsFor, VarPtr(id)
    NewFilled = SysComRaw("", VarPtr(id), "", hr)
    If NewFilled <> 0 Then hr = Fill(NewFilled, Bag)
End Function

' ---------------------------------------------------------------- any event, for ObjectEvent
' +0 the table, +8 the count, +16 the HostControl (0: over), +24 the description of the events, +32 the connection point, +40 its cookie, +48 the IID.

Public Function TellerNew(ByVal Host As LongLong, ByVal Obj As LongLong) As LongLong
    Dim g As Guid, p As LongLong, ti As LongLong, a As LongLong, n As Long, k As Long, flags As Long, ref As LongLong, ev As LongLong, s As LongLong
    Dim iid(0 To 1) As LongLong
    g.Lo = &H101ABAB4B196B283^: g.Hi = CP_TAIL                              ' IProvideClassInfo
    p = SysComQuery(Obj, VarPtr(g))
    If p = 0 Then Exit Function
    If ComCall(p, 3, VarPtr(ti)) < 0 Then ti = 0
    If ti = 0 Then ObjRelease p: Exit Function
    k = ComCall(ti, 3, VarPtr(a))
    If k = 2 Then ev = ti: k = ComCall(p, 4, 1, VarPtr(iid(0)))             ' (a control of UBE's on Linux: the names of the events, OleAut.OleClassInfo)
    ObjRelease p
    If ev = 0 And k >= 0 Then n = MemInteger(a + 52): ComCallNone ti, 19, a      ' TYPEATTR.cImplTypes
    For k = 0 To n - 1
        If ComCall(ti, 9, k, VarPtr(flags)) >= 0 Then
            If (flags And 3) = 3 Then
                If ComCall(ti, 8, k, VarPtr(ref)) >= 0 Then If ComCall(ti, 14, MemLong(VarPtr(ref)), VarPtr(ev)) < 0 Then ev = 0
                Exit For
            End If
        End If
    Next
    If ev <> ti Then ObjRelease ti
    If ev = 0 Then Exit Function
    s = MemAlloc(64)
    MemLongLong(s) = VarPtr(TellTable(0))
    MemLongLong(s + 8) = 1
    MemLongLong(s + 16) = Host
    MemLongLong(s + 24) = ev
    If ev = ti Then
        MemCopy s + 48, VarPtr(iid(0)), 16
    ElseIf ComCall(ev, 3, VarPtr(a)) >= 0 Then
        MemCopy s + 48, a, 16: ComCallNone ev, 19, a
    End If
    g.Lo = &H101ABAB4B196B284^
    p = SysComQuery(Obj, VarPtr(g))
    If p <> 0 Then
        If ComCall(p, 4, s + 48, s + 32) < 0 Then MemLongLong(s + 32) = 0
        ObjRelease p
    End If
    If MemLongLong(s + 32) <> 0 Then
        If ComCall(MemLongLong(s + 32), 5, s, s + 40) >= 0 Then TellerNew = s: Exit Function
        ObjRelease MemLongLong(s + 32)
    End If
    k = TeRelease(s)
End Function

Private Sub ComCallNone(ByVal Obj As LongLong, ByVal Slot As Long, ByVal A As LongLong)
    Dim k As Long
    k = ComCall(Obj, Slot, A)
End Sub

Public Sub TellerEnd(ByVal T As LongLong)
    Dim k As Long
    MemLongLong(T + 16) = 0
    k = ComCall(MemLongLong(T + 32), 6, MemLong(T + 40))
    ObjRelease MemLongLong(T + 32)
    k = TeRelease(T)
End Sub

Public Function TeRelease(ByVal This As LongLong) As Long
    TeRelease = AtomicAdd(MemLongLong(This + 8), -1)
    If TeRelease <> 0 Then Exit Function
    ObjRelease MemLongLong(This + 24)
    MemFree This
End Function

Public Function TeQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim lo As LongLong, hi As LongLong, k As Long
    lo = MemLongLong(Iid): hi = MemLongLong(Iid + 8)
    MemLongLong(Out) = 0
    If Not (hi = TAIL And (lo = 0 Or lo = &H20400)) Then
        If lo <> MemLongLong(This + 48) Or hi <> MemLongLong(This + 56) Then TeQuery = E_NOINTERFACE: Exit Function
    End If
    MemLongLong(Out) = This
    k = EnumAddRef(This)
End Function

Public Function TeInvoke(ByVal This As LongLong, ByVal Id As Long, ByVal Iid As LongLong, ByVal Lcid As Long, ByVal Flags As Long, _
    ByVal Params As LongLong, ByVal Result As LongLong, ByVal Trouble1 As LongLong, ByVal WrongAt As LongLong) As Long
    Dim k As Long
    If MemLongLong(This + 16) = 0 Then Exit Function
    k = EnumAddRef(This)
    TeInvoke = ComEvent(This, Id, Params)
    k = TeRelease(This)
End Function

' SysCom.Serve: the event Id came with Count arguments, whose addresses are at Places.
Public Function TeTell(ByVal This As LongLong, ByVal Id As Long, ByVal Places As LongLong, ByVal Count As Long) As Long
    Dim texts(0 To 63) As LongLong, n As Long, k As Long, all As String, nm As String, s As String, c As HostControl, i As EventInfo
    Set c = ObjectAt(MemLongLong(This + 16))
    If c Is Nothing Then Exit Function
    If ComCall(MemLongLong(This + 24), 7, Id, VarPtr(texts(0)), 64, VarPtr(n)) < 0 Then n = 0
    For k = 0 To n - 1
        s = StrTake(OwnText(texts(k)))
        SysFreeString texts(k)
        If k = 0 Then nm = s Else If k <= Count Then all = all & "|" & s
    Next
    For k = IIf(n > 0, n, 1) To Count
        all = all & "|Param" & k
    Next
    Set i = New EventInfo
    i.Start nm, Mid$(all, 2), Places
    c.RaiseObject i
    i.Finish
End Function
