Attribute VB_Name = "Ports"
' The property pages of ActiveX controls (compiler/DESIGN.md "Property pages"), as other programs see them: each page is an object with
' IPropertyPage2, and a control tells of its pages with ISpecifyPropertyPages and IPerPropertyBrowsing. The module that the compiler writes for
' the component calls PagesReady; SysServe and Carriers ask through ServePages and CarryPages, so a component without pages has none of this.
Option Explicit

Private Const E_NOTIMPL As Long = &H80004001
Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_POINTER As Long = &H80004003
Private Const E_OUTOFMEMORY As Long = &H8007000E
Private Const E_UNEXPECTED As Long = &H8000FFFF
Private Const NO_PAGE As Long = &H80040204             ' PERPROP_E_NOPAGEAVAILABLE
Private Const TAIL As LongLong = &H46000000000000C0^
Private Const CP_TAIL As LongLong = &H071D3400AA009CB6^
Private Const PP_TAIL As LongLong = &H13C72E2B0008ED84^

Private PageName() As String      ' per page its name, in small letters,
Private PageText() As String      ' "library.name" as it is written,
Private PageId() As LongLong      ' and its CLSID as two halves (2 * i, 2 * i + 1)
Private PageGuid() As String
Private PageCount As Long
Private PortTable(0 To 14) As LongLong
Private NamesTable(0 To 3) As LongLong
Private BrowseTable(0 To 6) As LongLong

' Table: "name|GUID;name|GUID...".
Public Sub PagesReady(ByVal Library As String, ByVal Table As String)
    Dim rows() As String, k As Long, at As Long
    rows = Split(Table, ";")
    PageCount = UBound(rows) + 1
    ReDim PageName(0 To PageCount): ReDim PageText(0 To PageCount): ReDim PageGuid(0 To PageCount): ReDim PageId(0 To 2 * PageCount + 1)
    For k = 0 To PageCount - 1
        at = InStr(rows(k), "|")
        PageName(k) = LCase$(Left$(rows(k), at - 1))
        PageText(k) = Library & "." & Left$(rows(k), at - 1)
        PageGuid(k) = "{" & Mid$(rows(k), at + 1) & "}"
        ReadGuid Mid$(rows(k), at + 1), VarPtr(PageId(2 * k))
    Next
    ServePages = AddressOf AskPages
    CarryPages = AddressOf AskControl
End Sub

Private Function PageAt(ByVal Name As String) As Long
    For PageAt = 0 To PageCount - 1
        If PageName(PageAt) = LCase$(Name) Then Exit Function
    Next
    PageAt = -1
End Function

' SysServe asks. What -1: the number of the page with the CLSID at A, or -1; -2: the pages into the registry (A 1) or out of it, B 1: only for
' the user; else a new page of that number, the interface A of it to B.
Public Function AskPages(ByVal What As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim k As Long
    If What = -1 Then
        AskPages = -1
        For k = 0 To PageCount - 1
            If PageId(2 * k) = MemLongLong(A) And PageId(2 * k + 1) = MemLongLong(A + 8) Then AskPages = k: Exit Function
        Next
    ElseIf What = -2 Then
        For k = 0 To PageCount - 1
            AskPages = OleRegisterClass(PageText(k), PageGuid(k), "", A, B)
            If AskPages <> 0 Then Exit Function
        Next
    Else
        AskPages = PortNew(What, A, B)
    End If
End Function

' Carriers asks, about the control at At. Iid 0: its pages are to be opened, Info is the window that waits.
Public Function AskControl(ByVal At As LongLong, ByVal Info As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim c As UserControl, o As PageOpener
    If Iid = 0 Then
        On Error GoTo Failed
        Set c = VisualAt(At)
        ObjFromProgram "%", VarPtr(o)
        AskControl = E_NOTIMPL
        If o.OpenPages(c, TopWindowOf(Info)) Then AskControl = 0
        Exit Function
Failed:
        AskControl = ComTell(0, 0)
        Exit Function
    End If
    AskControl = E_NOINTERFACE
    If MemLongLong(Iid) = &H101ABAB4B196B28B^ And MemLongLong(Iid + 8) = CP_TAIL Then
        Set c = VisualAt(At)
        If c.PageNames = "" Then Exit Function
        NamesTable(0) = AddressOf SideQuery: NamesTable(1) = AddressOf EnumAddRef: NamesTable(2) = AddressOf EnumRelease
        NamesTable(3) = AddressOf NamGet
        MemLongLong(Out) = SideNew(VarPtr(NamesTable(0)), At, Info)
        AskControl = 0
    ElseIf MemLongLong(Iid) = &H101B3845376BD3AA^ And MemLongLong(Iid + 8) = PP_TAIL Then
        BrowseTable(0) = AddressOf SideQuery: BrowseTable(1) = AddressOf EnumAddRef: BrowseTable(2) = AddressOf EnumRelease
        BrowseTable(3) = AddressOf BroShow: BrowseTable(4) = AddressOf BroPage: BrowseTable(5) = AddressOf BroList: BrowseTable(6) = AddressOf BroValue
        MemLongLong(Out) = SideNew(VarPtr(BrowseTable(0)), At, Info)
        AskControl = 0
    End If
End Function

' ---------------------------------------------------------------- ISpecifyPropertyPages, IPerPropertyBrowsing

' Out gets how many CLSIDs there are, and where they are.
Public Function NamGet(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim c As UserControl, names() As String, i As Long, k As Long, n As Long, p As LongLong
    If Out = 0 Then NamGet = E_POINTER: Exit Function
    MemLongLong(Out) = 0: MemLongLong(Out + 8) = 0
    Set c = VisualAt(MemLongLong(This + 16))
    names = Split(c.PageNames, "|")
    p = OleRoom(16 * (UBound(names) + 1))
    If p = 0 Then NamGet = E_OUTOFMEMORY: Exit Function
    For i = 0 To UBound(names)
        k = PageAt(names(i))
        If k >= 0 Then MemCopy p + 16 * n, VarPtr(PageId(2 * k)), 16: n = n + 1
    Next
    MemLong(Out) = n
    MemLongLong(Out + 8) = p
End Function

Public Function BroShow(ByVal This As LongLong, ByVal Id As Long, ByVal Out As LongLong) As Long
    If Out <> 0 Then MemLongLong(Out) = 0
    BroShow = 1                                      ' S_FALSE: the container writes the value itself
End Function

' The page of the property Id (Attribute Name.VB_ProcData.VB_Invoke_Property).
Public Function BroPage(ByVal This As LongLong, ByVal Id As Long, ByVal Out As LongLong) As Long
    Dim c As UserControl, s As String, at As Long, k As Long
    If Out = 0 Then BroPage = E_POINTER: Exit Function
    MemLongLong(Out) = 0: MemLongLong(Out + 8) = 0
    BroPage = NO_PAGE
    Set c = VisualAt(MemLongLong(This + 16))
    s = c.PageOf(NameOfMember(MemLongLong(This + 16), Id))
    If s = "" Then Exit Function
    k = PageAt(s)
    If k < 0 Then Exit Function
    MemCopy Out, VarPtr(PageId(2 * k)), 16
    BroPage = 0
End Function

Public Function BroList(ByVal This As LongLong, ByVal Id As Long, ByVal Texts As LongLong, ByVal Cookies As LongLong) As Long
    BroList = E_NOTIMPL
End Function

Public Function BroValue(ByVal This As LongLong, ByVal Id As Long, ByVal Cookie As Long, ByVal Out As LongLong) As Long
    BroValue = E_NOTIMPL
End Function

' The name of the member Id of the object at At, "": it has none.
Private Function NameOfMember(ByVal At As LongLong, ByVal Id As Long) As String
    Dim g As Guid, p As LongLong
    g.Lo = &H20400^: g.Hi = TAIL
    If ComQuery(At, VarPtr(g), VarPtr(p)) < 0 Then Exit Function
    NameOfMember = OleMemberName(p, Id)
    ObjRelease p
End Function

' ---------------------------------------------------------------- IPropertyPage2
' +0 the table, +8 its count, +16 the page (a PropertyPage on a Carrier), +24 the IPropertyPageSite, +32 1: it was put into a window,
' +40 the first object that it is about, as IDispatch.

' A new page of number Number, its interface Iid to Out.
Private Function PortNew(ByVal Number As Long, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim page As PropertyPage, b As PageBox, o As Object, t As LongLong, c As Carrier
    On Error GoTo Failed
    MemLongLong(Out) = 0
    Set page = NewPage(PageName(Number))
    If page Is Nothing Then PortNew = E_UNEXPECTED: Exit Function
    Set b = New PageBox
    b.TakePage page
    Set o = CarryNew(b, 0)
    Set c = page.CarriedBy
    c.Settle Nothing
    PortTable(1) = AddressOf EnumAddRef: PortTable(2) = AddressOf PortRelease
    PortTable(3) = AddressOf PortSite: PortTable(4) = AddressOf PortActivate: PortTable(5) = AddressOf PortLeave: PortTable(6) = AddressOf PortInfo
    PortTable(7) = AddressOf PortObjects: PortTable(8) = AddressOf PortShow: PortTable(9) = AddressOf PortMove: PortTable(10) = AddressOf PortDirty
    PortTable(11) = AddressOf PortApply: PortTable(12) = AddressOf PortHelp: PortTable(13) = AddressOf PortKey: PortTable(14) = AddressOf PortEdit
    PortTable(0) = AddressOf PortQuery
    t = MemAlloc(48)
    MemZero t, 48
    MemLongLong(t) = VarPtr(PortTable(0))
    MemLongLong(t + 8) = 1
    MemLongLong(t + 16) = ObjPtr(page)
    ObjAddRef ObjPtr(page)
    ServeHold 1
    PortNew = PortQuery(t, Iid, Out)
    PortRelease t
    Exit Function
Failed:
    PortNew = ComTell(0, 0)
End Function

Private Function PageIn(ByVal This As LongLong) As PropertyPage
    Set PageIn = VisualAt(MemLongLong(This + 16))
End Function

Private Function CarrierIn(ByVal This As LongLong) As Carrier
    Set CarrierIn = PageIn(This).CarriedBy
End Function

Public Function PortQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim lo As LongLong, hi As LongLong, k As Long
    If Out = 0 Then PortQuery = E_POINTER: Exit Function
    lo = MemLongLong(Iid): hi = MemLongLong(Iid + 8)
    MemLongLong(Out) = 0
    If Not ((lo = 0 And hi = TAIL) Or (lo = &H101ABAB4B196B28D^ And hi = CP_TAIL) Or (lo = &H101B24AC01E44665^ And hi = PP_TAIL)) Then PortQuery = E_NOINTERFACE: Exit Function
    MemLongLong(Out) = This
    k = EnumAddRef(This)
End Function

Public Function PortRelease(ByVal This As LongLong) As Long
    PortRelease = AtomicAdd(MemLongLong(This + 8), -1)
    If PortRelease > 0 Then Exit Function
    PageIn(This).LetControlsGo
    Drop This + 24
    Drop This + 40
    ObjRelease MemLongLong(This + 16)
    MemFree This
    ServeHold -1
End Function

' The object whose address is at Place is not needed any more.
Private Sub Drop(ByVal Place As LongLong)
    Dim p As LongLong
    p = MemLongLong(Place)
    MemLongLong(Place) = 0
    If p <> 0 Then ObjRelease p
End Sub

Public Function PortSite(ByVal This As LongLong, ByVal Site As LongLong) As Long
    If Site <> 0 Then ObjAddRef Site
    Drop This + 24
    MemLongLong(This + 24) = Site
End Function

' (the size of a dialog's page is that of the .pag)
Public Function PortActivate(ByVal This As LongLong, ByVal Window As LongLong, ByVal Place As LongLong, ByVal IsModal As Long) As Long
    If Place = 0 Then PortActivate = E_POINTER: Exit Function
    If MemLongLong(This + 32) <> 0 Then PortActivate = E_UNEXPECTED: Exit Function
    On Error GoTo Failed
    CarrierIn(This).PutInto Window, Place
    MemLongLong(This + 32) = 1
    Exit Function
Failed:
    PortActivate = ComTell(0, 0)
End Function

Public Function PortLeave(ByVal This As LongLong) As Long
    If MemLongLong(This + 32) = 0 Then PortLeave = E_UNEXPECTED: Exit Function
    MemLongLong(This + 32) = 0
    CarrierIn(This).PutAway
End Function

' PROPPAGEINFO: +0 its size, +8 the title, +16 the size of the page, +24 a text, +32 the help file, +40 the topic.
Public Function PortInfo(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim s As String, c As Carrier, page As PropertyPage
    If Out = 0 Then PortInfo = E_POINTER: Exit Function
    Set page = PageIn(This)
    Set c = page.CarriedBy
    MemZero Out + 8, 40
    s = page.Caption & vbNullChar
    MemLongLong(Out + 8) = OleRoom(LenB(s))
    If MemLongLong(Out + 8) = 0 Then PortInfo = E_OUTOFMEMORY: Exit Function
    MemCopy MemLongLong(Out + 8), StrPtr(s), LenB(s)
    MemLong(Out + 16) = c.PixelsWide: MemLong(Out + 20) = c.PixelsHigh
    If page.HelpContextID = 0 Or App.HelpFile = "" Then Exit Function
    s = App.HelpFile & vbNullChar
    MemLongLong(Out + 32) = OleRoom(LenB(s))
    If MemLongLong(Out + 32) <> 0 Then MemCopy MemLongLong(Out + 32), StrPtr(s), LenB(s): MemLong(Out + 40) = page.HelpContextID
End Function

' The controls that are selected; none: the page lets them go.
Public Function PortObjects(ByVal This As LongLong, ByVal Count As Long, ByVal List As LongLong) As Long
    Dim all As Collection, i As Long, g As Guid, p As LongLong, v As Variant, w(0 To 2) As LongLong, o As Object, u As UserControl, looks As String, page As PropertyPage
    On Error GoTo Failed
    Drop This + 40
    Set page = PageIn(This)
    If Count = 0 Then page.LetControlsGo: Exit Function
    If List = 0 Then PortObjects = E_POINTER: Exit Function
    Set all = New Collection
    For i = 0 To Count - 1
        g.Lo = &H20400^: g.Hi = TAIL
        PortObjects = ComCall(MemLongLong(List + 8 * i), 0, VarPtr(g), VarPtr(p))
        If PortObjects < 0 Then Exit Function
        w(0) = 9: w(1) = p
        ValueIn VarPtr(v), VarPtr(w(0))
        If i = 0 Then MemLongLong(This + 40) = p Else ObjRelease p
        Set o = v
        If i = 0 Then If TypeOf o Is UserControl Then Set u = o: looks = u.LooksOf
        all.Add o
    Next
    PortObjects = 0
    page.Watch AddressOf PortTells, This, looks
    page.TakeControls all
    Exit Function
Failed:
    PortObjects = ComTell(0, 0)
End Function

' The page's Changed is another one now.
Public Function PortTells(ByVal This As LongLong, ByVal IsChanged As LongLong) As LongLong
    If MemLongLong(This + 24) <> 0 Then PortTells = ComCall(MemLongLong(This + 24), 3, IIf(IsChanged <> 0, 1, 4))      ' PROPPAGESTATUS_DIRTY, _CLEAN
End Function

Public Function PortShow(ByVal This As LongLong, ByVal How As Long) As Long
    If MemLongLong(This + 32) = 0 Then PortShow = E_UNEXPECTED: Exit Function
    CarrierIn(This).ShowIn How
End Function

Public Function PortMove(ByVal This As LongLong, ByVal Place As LongLong) As Long
    If Place = 0 Then PortMove = E_POINTER: Exit Function
    CarrierIn(This).TakePlace Place
End Function

Public Function PortDirty(ByVal This As LongLong) As Long
    PortDirty = IIf(PageIn(This).Changed, 0, 1)
End Function

Public Function PortApply(ByVal This As LongLong) As Long
    On Error GoTo Failed
    If MemLongLong(This + 40) = 0 Then PortApply = E_UNEXPECTED: Exit Function
    PageIn(This).Apply
    Exit Function
Failed:
    PortApply = ComTell(0, 0)
End Function

Public Function PortHelp(ByVal This As LongLong, ByVal Folder As LongLong) As Long
    Dim page As PropertyPage
    Set page = PageIn(This)
    If page.HelpContextID = 0 Or App.HelpFile = "" Then PortHelp = E_NOTIMPL: Exit Function
    On Error GoTo Failed
    OtherWindows.ShowHelp page.Handle, App.HelpFile, page.HelpContextID
    Exit Function
Failed:
    PortHelp = ComTell(0, 0)
End Function

Public Function PortKey(ByVal This As LongLong, ByVal Msg As LongLong) As Long
    If Msg = 0 Then PortKey = E_POINTER: Exit Function
    ' (Tab, while the focus is on the dialog itself: it comes in)
    If MemLong(Msg + 8) = 256 And MemLongLong(Msg + 16) = 9 And Win32.GetKeyState(17) >= 0 Then If CarrierIn(This).TabIn() Then Exit Function
    PortKey = CarrierIn(This).TakesKey(Msg)
    ' (Alt with a letter, while the focus is on the dialog itself)
    If PortKey <> 0 And MemLong(Msg + 8) = 260 Then If CarrierIn(This).PressLetter(Msg) Then PortKey = 0
    If PortKey <> 0 And MemLongLong(This + 24) <> 0 Then PortKey = ComCall(MemLongLong(This + 24), 6, Msg)
    If PortKey < 0 Then PortKey = 1
End Function

' The property Id of the control is to be edited.
Public Function PortEdit(ByVal This As LongLong, ByVal Id As Long) As Long
    Dim s As String
    If MemLongLong(This + 40) = 0 Then PortEdit = E_UNEXPECTED: Exit Function
    On Error GoTo Failed
    s = OleMemberName(MemLongLong(This + 40), Id)
    If s <> "" Then PageIn(This).Edit s
    Exit Function
Failed:
    PortEdit = ComTell(0, 0)
End Function
