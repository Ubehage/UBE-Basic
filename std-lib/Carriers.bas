Attribute VB_Name = "Carriers"
' ActiveX controls (compiler/DESIGN.md "ActiveX controls"): the interfaces of OLE that a container calls. Each is a small object that holds the
' UserControl (SysServe.SideNew); what it does is in the control's Carrier. The module that the compiler writes for the component
' (ComServer.WriteServer) makes a control with CarryNew.
Option Explicit

Private Const E_NOTIMPL As Long = &H80004001
Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_POINTER As Long = &H80004003
Private Const E_FAIL As Long = &H80004005
Private Const E_INVALIDARG As Long = &H80070057
Private Const DV_E_DVASPECT As Long = &H8004006B
Private Const CONNECT_E_ADVISELIMIT As Long = &H80040201
Private Const OLE_E_NOCONNECTION As Long = &H80040004
Private Const OLE_S_USEREG As Long = &H40000
Private Const TAIL As LongLong = &H46000000000000C0^
Private Const CP_TAIL As LongLong = &H071D3400AA009CB6^
Private Const MARK_1 As Long = &H31454255          ' "UBE1": what a control writes into a stream

Public CarryPages As LongLong     ' Ports.AskControl, in a component with property pages
Private ObjectTable(0 To 23) As LongLong
Private PlaceTable(0 To 10) As LongLong
Private ActiveTable(0 To 9) As LongLong
Private ControlTable(0 To 6) As LongLong
Private ViewTable(0 To 15) As LongLong
Private StreamTable(0 To 8) As LongLong
Private StorageTable(0 To 9) As LongLong
Private BagTable(0 To 7) As LongLong
Private QuickTable(0 To 5) As LongLong

' A new control on a form of its own. Box: what a form would see of it, Misc: its OLEMISC_ flags.
Public Function CarryNew(ByVal Box As VBControlExtender, ByVal Misc As Long) As Object
    Dim c As Carrier
    ServeControl = AddressOf CarryAsk
    CarryProc = AddressOf CarryFocus
    LooksReady
    Set c = New Carrier
    Set CarryNew = c.Load1(Box, Misc)
End Function

' The form of the control at At, or Nothing when it is no control that others have.
Private Function CarrierOf(ByVal At As LongLong) As Carrier
    Dim c As UserControl
    Set c = VisualAt(At)
    Set CarrierOf = c.CarriedBy
End Function

Private Function Mine(ByVal This As LongLong) As Carrier
    Set Mine = CarrierOf(MemLongLong(This + 16))
End Function

' SysServe asks. Info -3: whether At is such a control (0); -1: Iid, an IPropertyNotifySink, wants to be told, Out gets its number; -2: the
' one with the number Iid does not any more. Else Out gets the interface Iid.
Public Function CarryAsk(ByVal At As LongLong, ByVal Info As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim o As Object, c As Carrier, n As Long, lo As LongLong, t As LongLong
    CarryAsk = E_NOINTERFACE
    ObjAddRef At
    MemLongLong(VarPtr(o)) = At
    If Not TypeOf o Is UserControl Then Exit Function
    Set c = CarrierOf(At)
    If c Is Nothing Then Exit Function
    Select Case Info
    Case -3: CarryAsk = 0: Exit Function
    Case -2: CarryAsk = IIf(c.DropSink(8, CLng(Iid)), 0, &H80040200): Exit Function
    Case -1
        n = c.AddSink(8, Iid)
        MemLong(Out) = n
        CarryAsk = IIf(n = 0, CONNECT_E_ADVISELIMIT, 0)
        Exit Function
    End Select
    If ObjectTable(0) = 0 Then FillTables
    lo = MemLongLong(Iid)
    Select Case MemLongLong(Iid + 8)
    Case TAIL
        Select Case lo
        Case &H112: t = VarPtr(ObjectTable(0))
        Case &H113, &H114: t = VarPtr(PlaceTable(0))
        Case &H117: t = VarPtr(ActiveTable(0))
        Case &H10D, &H127: t = VarPtr(ViewTable(0))
        Case &H10C, &H109: t = VarPtr(StreamTable(0))
        Case &H10A: t = VarPtr(StorageTable(0))
        End Select
    Case CP_TAIL: If lo = &H101ABAB4B196B288^ Then t = VarPtr(ControlTable(0))
    Case &H13C72E2B00082DAE^: If lo = &H101B4E077FD52380^ Then t = VarPtr(StreamTable(0))
    Case &H51B84B00AA003581^: If lo = &H11CE42CB37D84F60^ Then t = VarPtr(BagTable(0))
    Case &H364803C9A00086BF^: If lo = &H11CF62FECF51ED10^ Then t = VarPtr(QuickTable(0))
    Case &H293B3E00AA00C88B^: If lo = &H101B5EF41C2056CC^ Then If c.MayBeBare Then t = VarPtr(PlaceTable(0))      ' IOleInPlaceObjectWindowless
    Case &HB80A6000AA00CFA0^: If lo = &H11CE0C963AF24292^ Then If c.MayBeBare Then t = VarPtr(ViewTable(0))       ' IViewObjectEx
    End Select
    If t = 0 Then
        If CarryPages <> 0 Then CarryAsk = ComCall(CarryPages, -1, At, Info, Iid, Out)
        Exit Function
    End If
    MemLongLong(Out) = SideNew(t, At, Info)
    CarryAsk = 0
End Function

' The IOleInPlaceActiveObject of the control at At, counted.
Public Function CarryActive(ByVal At As LongLong) As LongLong
    Dim g As Guid
    g.Lo = &H117: g.Hi = TAIL
    If ComQuery(At, VarPtr(g), VarPtr(CarryActive)) < 0 Then CarryActive = 0
End Function

' WM_SETFOCUS and WM_KILLFOCUS of every window here; W is the other window.
Public Function CarryFocus(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim v As Visual, f As Form, c As Carrier
    Set v = VisualOf(hWnd)
    If v Is Nothing Then Exit Function
    Set f = v.FormOf()
    If f Is Nothing Then Exit Function
    Set f = f.RealForm()
    If Not f.IsCarrier Then Exit Function
    Set c = f
    c.FocusSeen Msg = 7, W
End Function

Private Sub FillTables()
    Dim t As LongLong, k As Long
    For k = 0 To 8
        t = Choose(k + 1, VarPtr(ObjectTable(0)), VarPtr(PlaceTable(0)), VarPtr(ActiveTable(0)), VarPtr(ControlTable(0)), VarPtr(ViewTable(0)), _
            VarPtr(StreamTable(0)), VarPtr(StorageTable(0)), VarPtr(BagTable(0)), VarPtr(QuickTable(0)))
        MemLongLong(t + 8) = AddressOf EnumAddRef: MemLongLong(t + 16) = AddressOf EnumRelease
        If k > 0 Then MemLongLong(t) = AddressOf SideQuery
    Next
    ObjectTable(3) = AddressOf ObSetSite: ObjectTable(4) = AddressOf ObGetSite: ObjectTable(5) = AddressOf ObNames
    ObjectTable(6) = AddressOf ObClose: ObjectTable(7) = AddressOf ObNo2: ObjectTable(8) = AddressOf ObNo3: ObjectTable(9) = AddressOf ObNo3
    ObjectTable(10) = AddressOf ObNo2: ObjectTable(11) = AddressOf ObVerb: ObjectTable(12) = AddressOf ObVerbs: ObjectTable(13) = AddressOf ObFine
    ObjectTable(14) = AddressOf ObFine: ObjectTable(15) = AddressOf CarryClassId: ObjectTable(16) = AddressOf ObType
    ObjectTable(17) = AddressOf ObSetExtent: ObjectTable(18) = AddressOf ObGetExtent: ObjectTable(19) = AddressOf ObAdvise
    ObjectTable(20) = AddressOf ObUnadvise: ObjectTable(21) = AddressOf ObNo1: ObjectTable(22) = AddressOf ObMisc: ObjectTable(23) = AddressOf ObNo1
    PlaceTable(3) = AddressOf PlWindow: PlaceTable(4) = AddressOf ObNo1: PlaceTable(5) = AddressOf PlLeave: PlaceTable(6) = AddressOf PlQuiet
    PlaceTable(7) = AddressOf PlRects: PlaceTable(8) = AddressOf ObNo0: PlaceTable(9) = AddressOf PlMessage: PlaceTable(10) = AddressOf ObNo1
    ActiveTable(3) = AddressOf PlWindow: ActiveTable(4) = AddressOf ObNo1: ActiveTable(5) = AddressOf AcKey: ActiveTable(6) = AddressOf ObFine1
    ActiveTable(7) = AddressOf ObFine1: ActiveTable(8) = AddressOf AcBorder: ActiveTable(9) = AddressOf ObFine1
    ControlTable(3) = AddressOf CoInfo: ControlTable(4) = AddressOf CoLetter: ControlTable(5) = AddressOf CoAmbient: ControlTable(6) = AddressOf CoFreeze
    ViewTable(3) = AddressOf ViDraw: ViewTable(4) = AddressOf ViColors: ViewTable(5) = AddressOf ViFreeze: ViewTable(6) = AddressOf ObNo1
    ViewTable(7) = AddressOf ViSetAdvise: ViewTable(8) = AddressOf ViGetAdvise: ViewTable(9) = AddressOf ViExtent
    ViewTable(10) = AddressOf ViRect: ViewTable(11) = AddressOf ViStatus: ViewTable(12) = AddressOf ViHit: ViewTable(13) = AddressOf ViHitRect
    ViewTable(14) = AddressOf ViNatural: ViewTable(15) = AddressOf ViPixels
    StreamTable(3) = AddressOf CarryClassId: StreamTable(4) = AddressOf PsDirty: StreamTable(5) = AddressOf PsLoad: StreamTable(6) = AddressOf PsSave
    StreamTable(7) = AddressOf PsSize: StreamTable(8) = AddressOf PsNew
    StorageTable(3) = AddressOf CarryClassId: StorageTable(4) = AddressOf PsDirty: StorageTable(5) = AddressOf StNew: StorageTable(6) = AddressOf StLoad
    StorageTable(7) = AddressOf StSave: StorageTable(8) = AddressOf ObFine1: StorageTable(9) = AddressOf ObFine
    BagTable(3) = AddressOf CarryClassId: BagTable(4) = AddressOf PsNew: BagTable(5) = AddressOf BaLoad: BagTable(6) = AddressOf BaSave
    BagTable(7) = AddressOf ObNo0
    QuickTable(3) = AddressOf QuAll: QuickTable(4) = AddressOf QuSetExtent: QuickTable(5) = AddressOf QuGetExtent
    ObjectTable(0) = AddressOf SideQuery
End Sub

' ---------------------------------------------------------------- what is not there, by the number of arguments, and what always goes well

Public Function ObNo0(ByVal This As LongLong) As Long
    ObNo0 = E_NOTIMPL
End Function

Public Function ObNo1(ByVal This As LongLong, ByVal A As LongLong) As Long
    ObNo1 = E_NOTIMPL
End Function

Public Function ObNo2(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    ObNo2 = E_NOTIMPL
End Function

Public Function ObNo3(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    ObNo3 = E_NOTIMPL
End Function

Public Function ObFine(ByVal This As LongLong) As Long
End Function

Public Function ObFine1(ByVal This As LongLong, ByVal A As LongLong) As Long
End Function

' ---------------------------------------------------------------- IOleObject

Public Function CarryClassId(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim once As Boolean
    If Out = 0 Then CarryClassId = E_POINTER: Exit Function
    MemCopy Out, ServeClassAt(MemLongLong(MemLongLong(This + 24) + 112) - 1, once), 16
End Function

Public Function ObSetSite(ByVal This As LongLong, ByVal Site As LongLong) As Long
    Mine(This).TakeClient Site
End Function

Public Function ObGetSite(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim p As LongLong
    If Out = 0 Then ObGetSite = E_POINTER: Exit Function
    p = Mine(This).Client
    If p <> 0 Then ObjAddRef p
    MemLongLong(Out) = p
End Function

Public Function ObNames(ByVal This As LongLong, ByVal App1 As LongLong, ByVal Name As LongLong) As Long
End Function

' Saving 0: what has changed is saved first; 2: the user is asked, which only a program with windows of its own does.
Public Function ObClose(ByVal This As LongLong, ByVal Saving As Long) As Long
    Dim c As Carrier, k As Long
    Set c = Mine(This)
    If Saving <> 1 And c.IsDirty And c.Client <> 0 Then k = ComCall(c.Client, 3): c.TellSinks 6
    c.LeavePlace
    c.TellSinks 7
End Function

Public Function ObVerb(ByVal This As LongLong, ByVal Verb As Long, ByVal Msg As LongLong, ByVal Site As LongLong, ByVal Index As Long, _
    ByVal Parent As LongLong, ByVal Place As LongLong) As Long
    Dim c As Carrier
    Set c = Mine(This)
    Select Case Verb
    Case -5: ObVerb = c.GoPlace(False)                                    ' OLEIVERB_INPLACEACTIVATE
    Case 0, -1                                                            ' OLEIVERB_PRIMARY, OLEIVERB_SHOW
        ObVerb = c.GoPlace(False)
    Case -4                                                               ' OLEIVERB_UIACTIVATE (Msg: Tab with Shift comes from behind)
        If Msg <> 0 Then If MemLong(Msg + 8) = 256 And MemLongLong(Msg + 16) = 9 Then ObVerb = c.GoPlace(True, True): Exit Function
        ObVerb = c.GoPlace(True)
    Case -3: c.LeavePlace                                                 ' OLEIVERB_HIDE
    Case -6                                                               ' OLEIVERB_DISCARDUNDOSTATE
    Case -7, 1                                                            ' OLEIVERB_PROPERTIES, and that of the control's menu
        ObVerb = c.ShowPages(Parent)
        If ObVerb <> 0 And CarryPages <> 0 Then ObVerb = ComCall(CarryPages, -1, MemLongLong(This + 16), Parent, 0, 0)
    Case Else: ObVerb = E_NOTIMPL
    End Select
End Function

Public Function ObVerbs(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    ObVerbs = OLE_S_USEREG
End Function

Public Function ObType(ByVal This As LongLong, ByVal Form1 As Long, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    ObType = OLE_S_USEREG
End Function

' Hundredths of a millimeter.
Private Function Metric(ByVal Pixels As Long) As Long
    Metric = Int(Pixels * 2540# / ScreenDpi() + 0.5)
End Function

Private Function Unmetric(ByVal Size As Long) As Long
    Unmetric = Int(Size * CDbl(ScreenDpi()) / 2540 + 0.5)
End Function

Public Function ObSetExtent(ByVal This As LongLong, ByVal Aspect As Long, ByVal Size As LongLong) As Long
    If Aspect <> 1 Then ObSetExtent = DV_E_DVASPECT: Exit Function
    If Size = 0 Then ObSetExtent = E_POINTER: Exit Function
    Mine(This).TakeSize Unmetric(MemLong(Size)), Unmetric(MemLong(Size + 4))
End Function

Public Function ObGetExtent(ByVal This As LongLong, ByVal Aspect As Long, ByVal Size As LongLong) As Long
    Dim c As Carrier
    If Size = 0 Then ObGetExtent = E_POINTER: Exit Function
    If Aspect <> 1 Then ObGetExtent = DV_E_DVASPECT: Exit Function
    Set c = Mine(This)
    MemLong(Size) = Metric(c.PixelsWide)
    MemLong(Size + 4) = Metric(c.PixelsHigh)
End Function

Public Function ObAdvise(ByVal This As LongLong, ByVal Sink As LongLong, ByVal Cookie As LongLong) As Long
    Dim n As Long
    If Sink = 0 Or Cookie = 0 Then ObAdvise = E_POINTER: Exit Function
    n = Mine(This).AddSink(0, Sink)
    MemLong(Cookie) = n
    If n = 0 Then ObAdvise = CONNECT_E_ADVISELIMIT
End Function

Public Function ObUnadvise(ByVal This As LongLong, ByVal Cookie As Long) As Long
    If Not Mine(This).DropSink(0, Cookie) Then ObUnadvise = OLE_E_NOCONNECTION
End Function

Public Function ObMisc(ByVal This As LongLong, ByVal Aspect As Long, ByVal Out As LongLong) As Long
    If Out = 0 Then ObMisc = E_POINTER: Exit Function
    If Aspect = 1 Then MemLong(Out) = Mine(This).Misc Else MemLong(Out) = 0
End Function

' ---------------------------------------------------------------- IOleInPlaceObject and IOleInPlaceActiveObject

Public Function PlWindow(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim c As Carrier
    If Out = 0 Then PlWindow = E_POINTER: Exit Function
    Set c = Mine(This)
    MemLongLong(Out) = 0
    If Not c.InPlace Or c.IsBare Or (c.Misc And &H400) <> 0 Then PlWindow = E_FAIL Else MemLongLong(Out) = c.Handle
End Function

Public Function PlLeave(ByVal This As LongLong) As Long
    Mine(This).LeavePlace
End Function

Public Function PlQuiet(ByVal This As LongLong) As Long
    Mine(This).ActNoMore
End Function

Public Function PlRects(ByVal This As LongLong, ByVal Place As LongLong, ByVal Clip As LongLong) As Long
    If Place = 0 Then PlRects = E_POINTER: Exit Function
    Mine(This).TakePlace Place
End Function

' IOleInPlaceObjectWindowless
Public Function PlMessage(ByVal This As LongLong, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong, ByVal Out As LongLong) As Long
    Dim c As Carrier, r As LongLong
    Set c = Mine(This)
    PlMessage = c.BareMessage(Msg, W, L, r)
    If Out <> 0 Then MemLongLong(Out) = r
End Function

Public Function AcKey(ByVal This As LongLong, ByVal Msg As LongLong) As Long
    AcKey = Mine(This).TakesKey(Msg)
End Function

Public Function AcBorder(ByVal This As LongLong, ByVal Place As LongLong, ByVal Window As LongLong, ByVal IsFrame As Long) As Long
End Function

' ---------------------------------------------------------------- IOleControl

Public Function CoInfo(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim c As Carrier, s As String, a() As Integer, i As Long
    If Out = 0 Then CoInfo = E_POINTER: Exit Function
    Set c = Mine(This)
    MemLongLong(Out + 8) = 0: MemLongLong(Out + 16) = 0
    If (c.Misc And &H1000) <> 0 Then MemLong(Out + 20) = 3                ' CTRLINFO_EATS_RETURN, CTRLINFO_EATS_ESCAPE
    s = c.Letters()
    c.KeepKeys 0
    If s = "" Then Exit Function
    ReDim a(0 To 3 * Len(s) - 1)                                          ' ACCEL: flags, key, number
    For i = 1 To Len(s)
        a(3 * i - 3) = 17                                                 ' FALT, FVIRTKEY
        a(3 * i - 2) = AscW(Mid$(s, i, 1))
        a(3 * i - 1) = i
    Next
    MemLongLong(Out + 8) = Win32.CreateAcceleratorTableW(VarPtr(a(0)), Len(s))
    c.KeepKeys MemLongLong(Out + 8)
    MemInteger(Out + 16) = Len(s)
End Function

Public Function CoLetter(ByVal This As LongLong, ByVal Msg As LongLong) As Long
    Dim done As Boolean
    If Msg <> 0 Then done = Mine(This).PressLetter(Msg)
End Function

Public Function CoAmbient(ByVal This As LongLong, ByVal Id As Long) As Long
    Mine(This).AmbientIs Id
End Function

Public Function CoFreeze(ByVal This As LongLong, ByVal Wanted As Long) As Long
    Mine(This).Freeze Wanted
End Function

' ---------------------------------------------------------------- IViewObject2

Public Function ViDraw(ByVal This As LongLong, ByVal Aspect As Long, ByVal Index As Long, ByVal A As LongLong, ByVal Device As LongLong, _
    ByVal TargetDc As LongLong, ByVal Dc As LongLong, ByVal Place As LongLong, ByVal WindowPlace As LongLong, ByVal Goes As LongLong, _
    ByVal B As LongLong) As Long
    Dim c As Carrier
    If Aspect <> 1 Then ViDraw = DV_E_DVASPECT: Exit Function
    If Place = 0 Then ViDraw = E_INVALIDARG: Exit Function
    Set c = Mine(This)
    If (c.Misc And &H400) <> 0 And Not c.Told(-709, True) = False Then Exit Function
    c.DrawAt Dc, MemLong(Place), MemLong(Place + 4), MemLong(Place + 8) - MemLong(Place), MemLong(Place + 12) - MemLong(Place + 4)
End Function

Public Function ViColors(ByVal This As LongLong, ByVal Aspect As Long, ByVal Index As Long, ByVal A As LongLong, ByVal Device As LongLong, _
    ByVal TargetDc As LongLong, ByVal Out As LongLong) As Long
    If Out <> 0 Then MemLongLong(Out) = 0
    ViColors = E_NOTIMPL
End Function

Public Function ViFreeze(ByVal This As LongLong, ByVal Aspect As Long, ByVal Index As Long, ByVal A As LongLong, ByVal Out As LongLong) As Long
    ViFreeze = E_NOTIMPL
End Function

Public Function ViSetAdvise(ByVal This As LongLong, ByVal Aspects As Long, ByVal Flags As Long, ByVal Sink As LongLong) As Long
    Mine(This).WatchView Aspects, Flags, Sink
End Function

Public Function ViGetAdvise(ByVal This As LongLong, ByVal Aspects As LongLong, ByVal Flags As LongLong, ByVal Sink As LongLong) As Long
    Dim a As Long, f As Long, p As LongLong
    p = Mine(This).ViewWatcher(a, f)
    If Aspects <> 0 Then MemLong(Aspects) = a
    If Flags <> 0 Then MemLong(Flags) = f
    If Sink = 0 Then Exit Function
    If p <> 0 Then ObjAddRef p
    MemLongLong(Sink) = p
End Function

Public Function ViExtent(ByVal This As LongLong, ByVal Aspect As Long, ByVal Index As Long, ByVal Device As LongLong, ByVal Size As LongLong) As Long
    ViExtent = ObGetExtent(This, Aspect, Size)
End Function

' ---- IViewObjectEx, of one that needs no window

Public Function ViRect(ByVal This As LongLong, ByVal Aspect As Long, ByVal Out As LongLong) As Long
    Dim c As Carrier
    If Out = 0 Then ViRect = E_POINTER: Exit Function
    If Aspect <> 1 Then ViRect = DV_E_DVASPECT: Exit Function
    Set c = Mine(This)
    MemLongLong(Out) = 0
    MemLong(Out + 8) = Metric(c.PixelsWide): MemLong(Out + 12) = Metric(c.PixelsHigh)
End Function

Public Function ViStatus(ByVal This As LongLong, ByVal Out As LongLong) As Long
    If Out = 0 Then ViStatus = E_POINTER: Exit Function
    MemLong(Out) = IIf(Mine(This).IsSolid, 1, 0)                          ' VIEWSTATUS_OPAQUE
End Function

' Place: a POINT, by value, in the units of Bounds (a RECT, the control's own place).
Public Function ViHit(ByVal This As LongLong, ByVal Aspect As Long, ByVal Bounds As LongLong, ByVal Place As LongLong, ByVal Close1 As Long, _
    ByVal Out As LongLong) As Long
    Dim c As Carrier, w As Long, h As Long, x As Long, y As Long
    If Bounds = 0 Or Out = 0 Then ViHit = E_POINTER: Exit Function
    If Aspect <> 1 Then ViHit = DV_E_DVASPECT: Exit Function
    Set c = Mine(This)
    MemLong(Out) = 0
    x = MemLong(VarPtr(Place)) - MemLong(Bounds): y = MemLong(VarPtr(Place) + 4) - MemLong(Bounds + 4)
    w = MemLong(Bounds + 8) - MemLong(Bounds): h = MemLong(Bounds + 12) - MemLong(Bounds + 4)
    If w <= 0 Or h <= 0 Or x < 0 Or y < 0 Or x >= w Or y >= h Then Exit Function
    If w <> c.PixelsWide Then x = Int(CDbl(x) * c.PixelsWide / w)
    If h <> c.PixelsHigh Then y = Int(CDbl(y) * c.PixelsHigh / h)
    MemLong(Out) = c.HitOf(x, y)
End Function

Public Function ViHitRect(ByVal This As LongLong, ByVal Aspect As Long, ByVal Bounds As LongLong, ByVal Area As LongLong, ByVal Close1 As Long, _
    ByVal Out As LongLong) As Long
    If Bounds = 0 Or Area = 0 Or Out = 0 Then ViHitRect = E_POINTER: Exit Function
    If Aspect <> 1 Then ViHitRect = DV_E_DVASPECT: Exit Function
    MemLong(Out) = 0
    If MemLong(Area) < MemLong(Bounds + 8) And MemLong(Area + 8) > MemLong(Bounds) And MemLong(Area + 4) < MemLong(Bounds + 12) And _
        MemLong(Area + 12) > MemLong(Bounds + 4) Then MemLong(Out) = 3
End Function

Public Function ViNatural(ByVal This As LongLong, ByVal Aspect As Long, ByVal Index As Long, ByVal Device As LongLong, ByVal Dc As LongLong, _
    ByVal Info As LongLong, ByVal Size As LongLong) As Long
    ViNatural = E_NOTIMPL
End Function

' Not one of OLE's: how UBE's own container on Linux has it drawn, where no context is known to more than one module.
Public Function ViPixels(ByVal This As LongLong, ByVal Bits As LongLong, ByVal Wide As Long, ByVal High As Long) As Long
    Mine(This).DrawPixels Bits, Wide, High
End Function

' ---------------------------------------------------------------- IPersistStreamInit: "UBE1", the size, how many bytes the PropertyBag has, those

Public Function PsDirty(ByVal This As LongLong) As Long
    PsDirty = IIf(Mine(This).IsDirty, 0, 1)
End Function

Public Function PsNew(ByVal This As LongLong) As Long
    On Error GoTo Failed
    Mine(This).Settle Nothing
    Exit Function
Failed:
    PsNew = ComTell(0, 0)
End Function

Private Function ReadAll(ByVal Stream As LongLong, ByVal At As LongLong, ByVal Count As Long) As Boolean
    Dim got As Long, n As Long
    Do While n < Count
        got = 0
        If ComCall(Stream, 3, At + n, Count - n, VarPtr(got)) < 0 Or got <= 0 Then Exit Function
        n = n + got
    Loop
    ReadAll = True
End Function

Public Function PsLoad(ByVal This As LongLong, ByVal Stream As LongLong) As Long
    Dim head(0 To 3) As Long, b() As Byte, bag As PropertyBag, c As Carrier
    If Stream = 0 Then PsLoad = E_POINTER: Exit Function
    On Error GoTo Failed
    PsLoad = E_FAIL
    If Not ReadAll(Stream, VarPtr(head(0)), 16) Then Exit Function
    If head(0) <> MARK_1 Or head(3) < 0 Then Exit Function
    Set bag = New PropertyBag
    If head(3) > 0 Then
        ReDim b(0 To head(3) - 1)
        If Not ReadAll(Stream, VarPtr(b(0)), head(3)) Then Exit Function
        bag.Contents = b
    End If
    Set c = Mine(This)
    If c.IsSettled Then Exit Function
    c.TakeSize Unmetric(head(1)), Unmetric(head(2))
    c.Settle bag
    PsLoad = 0
    Exit Function
Failed:
    PsLoad = ComTell(0, 0)
End Function

Public Function PsSave(ByVal This As LongLong, ByVal Stream As LongLong, ByVal Clean As Long) As Long
    Dim head(0 To 3) As Long, b() As Byte, c As Carrier, put As Long
    If Stream = 0 Then PsSave = E_POINTER: Exit Function
    On Error GoTo Failed
    Set c = Mine(This)
    b = c.Written().Contents
    head(0) = MARK_1: head(1) = Metric(c.PixelsWide): head(2) = Metric(c.PixelsHigh): head(3) = UBound(b) + 1
    PsSave = ComCall(Stream, 4, VarPtr(head(0)), 16, VarPtr(put))
    If PsSave < 0 Then Exit Function
    If head(3) > 0 Then PsSave = ComCall(Stream, 4, VarPtr(b(0)), head(3), VarPtr(put))
    If PsSave < 0 Then Exit Function
    PsSave = 0
    If Clean <> 0 Then c.IsDirty = False
    Exit Function
Failed:
    PsSave = ComTell(0, 0)
End Function

Public Function PsSize(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim b() As Byte
    If Out = 0 Then PsSize = E_POINTER: Exit Function
    On Error GoTo Failed
    b = Mine(This).Written().Contents
    MemLongLong(Out) = 17 + UBound(b)
    Exit Function
Failed:
    PsSize = ComTell(0, 0)
End Function

' ---------------------------------------------------------------- IPersistStorage: the same in its stream "Contents"

Public Function StNew(ByVal This As LongLong, ByVal Storage As LongLong) As Long
    StNew = PsNew(This)
End Function

Public Function StLoad(ByVal This As LongLong, ByVal Storage As LongLong) As Long
    Dim s As LongLong
    If Storage = 0 Then StLoad = E_POINTER: Exit Function
    StLoad = ComCall(Storage, 4, StrPtr("Contents"), 0, 16, 0, VarPtr(s))         ' STGM_SHARE_EXCLUSIVE
    If StLoad < 0 Then Exit Function
    StLoad = PsLoad(This, s)
    ObjRelease s
End Function

Public Function StSave(ByVal This As LongLong, ByVal Storage As LongLong, ByVal Same As Long) As Long
    Dim s As LongLong
    If Storage = 0 Then StSave = E_POINTER: Exit Function
    StSave = ComCall(Storage, 3, StrPtr("Contents"), &H1011, 0, 0, VarPtr(s))     ' STGM_CREATE, STGM_WRITE, STGM_SHARE_EXCLUSIVE
    If StSave < 0 Then Exit Function
    StSave = PsSave(This, s, 1)
    ObjRelease s
End Function

' ---------------------------------------------------------------- IPersistPropertyBag

Public Function BaLoad(ByVal This As LongLong, ByVal Bag As LongLong, ByVal Log As LongLong) As Long
    Dim b As FarBag, c As Carrier, x As Variant, y As Variant
    If Bag = 0 Then BaLoad = E_POINTER: Exit Function
    On Error GoTo Failed
    Set c = Mine(This)
    If c.IsSettled Then BaLoad = E_FAIL: Exit Function
    Set b = New FarBag
    b.Start Bag, Log, False
    If b.Fetch("_ExtentX", vbLong, x) And b.Fetch("_ExtentY", vbLong, y) Then c.TakeSize Unmetric(CLng(x)), Unmetric(CLng(y))
    c.Settle b
    b.Finish
    Exit Function
Failed:
    BaLoad = ComTell(0, 0)
    If Not b Is Nothing Then b.Finish
End Function

Public Function BaSave(ByVal This As LongLong, ByVal Bag As LongLong, ByVal Clean As Long, ByVal All As Long) As Long
    Dim b As FarBag, c As Carrier
    If Bag = 0 Then BaSave = E_POINTER: Exit Function
    On Error GoTo Failed
    Set c = Mine(This)
    Set b = New FarBag
    b.Start Bag, 0, All <> 0
    b.PutOut "_ExtentX", Metric(c.PixelsWide)
    b.PutOut "_ExtentY", Metric(c.PixelsHigh)
    c.WriteTo b
    b.Finish
    If Clean <> 0 Then c.IsDirty = False
    Exit Function
Failed:
    BaSave = ComTell(0, 0)
    If Not b Is Nothing Then b.Finish
End Function

' ---------------------------------------------------------------- IQuickActivate: what a container else asks for one by one

' Connects Sink to the events (Iid 0) or as IPropertyNotifySink: the cookie, 0 when that fails.
Private Function Joined(ByVal This As LongLong, ByVal Notify As Boolean, ByVal Sink As LongLong) As Long
    Dim g As Guid, all As LongLong, one As LongLong, info As LongLong
    If Sink = 0 Then Exit Function
    g.Lo = &H101ABAB4B196B284^: g.Hi = CP_TAIL                            ' IConnectionPointContainer
    If ComQuery(MemLongLong(This + 16), VarPtr(g), VarPtr(all)) < 0 Then Exit Function
    info = MemLongLong(This + 24)
    g.Lo = MemLongLong(info + 120): g.Hi = MemLongLong(info + 128)
    If Notify Then g.Lo = &H101AEFF19BFBBC02^: g.Hi = &H071D3400AA00ED84^
    If ComCall(all, 4, VarPtr(g), VarPtr(one)) >= 0 Then
        If ComCall(one, 5, Sink, VarPtr(Joined)) < 0 Then Joined = 0
        ObjRelease one
    End If
    ObjRelease all
End Function

Public Function QuAll(ByVal This As LongLong, ByVal Given As LongLong, ByVal Out As LongLong) As Long
    Dim c As Carrier, size As Long
    If Given = 0 Or Out = 0 Then QuAll = E_POINTER: Exit Function
    Set c = Mine(This)
    If MemLongLong(Given + 8) <> 0 Then c.TakeClient MemLongLong(Given + 8)
    If MemLongLong(Given + 16) <> 0 Then c.WatchView 1, 0, MemLongLong(Given + 16)
    size = MemLong(Out)
    If size > 24 Then MemZero Out + 24, size - 24
    MemLong(Out + 4) = c.Misc
    MemLong(Out + 8) = 0
    MemLong(Out + 12) = Joined(This, False, MemLongLong(Given + 32))
    MemLong(Out + 16) = Joined(This, True, MemLongLong(Given + 24))
    MemLong(Out + 20) = 0
End Function

Public Function QuSetExtent(ByVal This As LongLong, ByVal Size As LongLong) As Long
    QuSetExtent = ObSetExtent(This, 1, Size)
End Function

Public Function QuGetExtent(ByVal This As LongLong, ByVal Size As LongLong) As Long
    QuGetExtent = ObGetExtent(This, 1, Size)
End Function
