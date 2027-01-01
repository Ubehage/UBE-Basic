Attribute VB_Name = "OleBox"
' The OLE container control's side of OLE (vb6-lang/22-controls-b.md "OLE container control"; compiler/DESIGN.md "The OLE container"): what makes,
' loads and draws the objects of other programs, and the interfaces that such an object calls. What they do is in the control, OLE.cls. For each
' object there is one block of memory, its site: +0 its count, +8 the address of the control (0 when that has let the object go), and from +16 on for
' each interface 16 bytes: the address of its table and its number here. lin-lib has a module with the same procedures, where BoxStart gives False.
Option Explicit

Private Declare Function MakeNew Lib "ole32" Alias "OleCreate" (ByVal rclsid As LongPtr, ByVal riid As LongPtr, ByVal renderopt As Long, _
    ByVal pFormatEtc As LongPtr, ByVal pClientSite As LongPtr, ByVal pStg As LongPtr, ByVal ppvObj As LongPtr) As Long
Private Declare Function OleCreateFromFile Lib "ole32" (ByVal rclsid As LongPtr, ByVal lpszFileName As LongPtr, ByVal riid As LongPtr, _
    ByVal renderopt As Long, ByVal lpFormatEtc As LongPtr, ByVal pClientSite As LongPtr, ByVal pStg As LongPtr, ByVal ppvObj As LongPtr) As Long
Private Declare Function OleCreateLinkToFile Lib "ole32" (ByVal lpszFileName As LongPtr, ByVal riid As LongPtr, ByVal renderopt As Long, _
    ByVal lpFormatEtc As LongPtr, ByVal pClientSite As LongPtr, ByVal pStg As LongPtr, ByVal ppvObj As LongPtr) As Long
Private Declare Function OleCreateLink Lib "ole32" (ByVal pmkLinkSrc As LongPtr, ByVal riid As LongPtr, ByVal renderopt As Long, _
    ByVal lpFormatEtc As LongPtr, ByVal pClientSite As LongPtr, ByVal pStg As LongPtr, ByVal ppvObj As LongPtr) As Long
Private Declare Function OleCreateFromData Lib "ole32" (ByVal pSrcDataObj As LongPtr, ByVal riid As LongPtr, ByVal renderopt As Long, _
    ByVal pFormatEtc As LongPtr, ByVal pClientSite As LongPtr, ByVal pStg As LongPtr, ByVal ppvObj As LongPtr) As Long
Private Declare Function OleCreateLinkFromData Lib "ole32" (ByVal pSrcDataObj As LongPtr, ByVal riid As LongPtr, ByVal renderopt As Long, _
    ByVal pFormatEtc As LongPtr, ByVal pClientSite As LongPtr, ByVal pStg As LongPtr, ByVal ppvObj As LongPtr) As Long
Private Declare Function OleQueryCreateFromData Lib "ole32" (ByVal pSrcDataObject As LongPtr) As Long
Private Declare Function OleQueryLinkFromData Lib "ole32" (ByVal pSrcDataObject As LongPtr) As Long
Private Declare Function OleLoad Lib "ole32" (ByVal pStg As LongPtr, ByVal riid As LongPtr, ByVal pClientSite As LongPtr, ByVal ppvObj As LongPtr) As Long
Private Declare Function OleSave Lib "ole32" (ByVal pPS As LongPtr, ByVal pStg As LongPtr, ByVal fSameAsLoad As Long) As Long
Private Declare Function OleRun Lib "ole32" (ByVal pUnknown As LongPtr) As Long
Private Declare Function OleIsRunning Lib "ole32" (ByVal pObject As LongPtr) As Long
Private Declare Function OleSetContainedObject Lib "ole32" (ByVal pUnknown As LongPtr, ByVal fContained As Long) As Long
Private Declare Function OleGetClipboard Lib "ole32" (ByVal ppDataObj As LongPtr) As Long
Private Declare Function OleSetClipboard Lib "ole32" (ByVal pDataObj As LongPtr) As Long
Private Declare Function OleFlushClipboard Lib "ole32" () As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function OleDuplicateData Lib "ole32" (ByVal hSrc As LongPtr, ByVal cfFormat As Integer, ByVal uiFlags As Long) As LongPtr
Private Declare Function OleRegEnumFormatEtc Lib "ole32" (ByVal clsid As LongPtr, ByVal dwDirection As Long, ByVal ppenum As LongPtr) As Long
Private Declare Function OleRegEnumVerbs Lib "ole32" (ByVal clsid As LongPtr, ByVal ppenum As LongPtr) As Long
Private Declare Function OleConvertIStorageToOLESTREAM Lib "ole32" (ByVal pstg As LongPtr, ByVal lpolestream As LongPtr) As Long
Private Declare Function OleConvertOLESTREAMToIStorage Lib "ole32" (ByVal lpolestream As LongPtr, ByVal pstg As LongPtr, ByVal ptd As LongPtr) As Long
Private Declare Function CreateFileMoniker Lib "ole32" (ByVal lpszPathName As LongPtr, ByVal ppmk As LongPtr) As Long
Private Declare Function CreateItemMoniker Lib "ole32" (ByVal lpszDelim As LongPtr, ByVal lpszItem As LongPtr, ByVal ppmk As LongPtr) As Long
Private Declare Function CreateGenericComposite Lib "ole32" (ByVal pmkFirst As LongPtr, ByVal pmkRest As LongPtr, ByVal ppmkComposite As LongPtr) As Long
Private Declare Function CLSIDFromProgIDEx Lib "ole32" (ByVal lpszProgID As LongPtr, ByVal lpclsid As LongPtr) As Long
Private Declare Function ProgIDFromCLSID Lib "ole32" (ByVal clsid As LongPtr, ByVal lplpszProgID As LongPtr) As Long
Private Declare Sub CoTaskMemFree Lib "ole32" (ByVal pv As LongPtr)
Private Declare Sub ReleaseStgMedium Lib "ole32" (ByVal pMedium As LongPtr)
Private Declare Function CreateILockBytesOnHGlobal Lib "ole32" (ByVal hGlobal As LongPtr, ByVal fDeleteOnRelease As Long, ByVal pplkbyt As LongPtr) As Long
Private Declare Function StgCreateDocfileOnILockBytes Lib "ole32" (ByVal plkbyt As LongPtr, ByVal grfMode As Long, ByVal reserved As Long, _
    ByVal ppstgOpen As LongPtr) As Long
Private Declare Function SHCreateStdEnumFmtEtc Lib "shell32" (ByVal cfmt As Long, ByVal afmt As LongPtr, ByVal ppEnum As LongPtr) As Long
Private Declare Function OleUIInsertObjectW Lib "oledlg" (ByVal lpInsert As LongPtr) As Long
Private Declare Function OleUIPasteSpecialW Lib "oledlg" (ByVal lpPaste As LongPtr) As Long
Private Declare Function RegisterClipboardFormatW Lib "user32" (ByVal lpszFormat As LongPtr) As Long
Private Declare Function GetClipboardFormatNameW Lib "user32" (ByVal format As Long, ByVal lpszFormatName As LongPtr, ByVal cchMaxCount As Long) As Long
Private Declare Function GlobalAlloc Lib "kernel32" (ByVal uFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare Function GlobalSize Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Sub GetSystemTimeAsFileTime Lib "kernel32" (ByVal lpSystemTimeAsFileTime As LongPtr)
Private Declare Function CreateMetaFileW Lib "gdi32" (ByVal pszFile As LongPtr) As LongPtr
Private Declare Function CloseMetaFile Lib "gdi32" (ByVal hdc As LongPtr) As LongPtr
Private Declare Function DeleteMetaFile Lib "gdi32" (ByVal hmf As LongPtr) As Long
Private Declare Function GetMetaFileBitsEx Lib "gdi32" (ByVal hMF As LongPtr, ByVal cbBuffer As Long, ByVal lpData As LongPtr) As Long
Private Declare Function SetMetaFileBitsEx Lib "gdi32" (ByVal cbBuffer As Long, ByVal lpData As LongPtr) As LongPtr
Private Declare Function SetWindowExtEx Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpsz As LongPtr) As Long
Private Declare Function SetWindowOrgEx Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lppt As LongPtr) As Long
Private Declare Function SetMapMode Lib "gdi32" (ByVal hdc As LongPtr, ByVal iMode As Long) As Long

Private Const TAIL As LongLong = &H46000000000000C0^
Private Const E_NOTIMPL As Long = &H80004001
Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_FAIL As Long = &H80004005
Private Const NO_FORMAT As Long = &H80040064                ' DV_E_FORMATETC
Private Const NO_ADVICE As Long = &H80040003                ' OLE_E_ADVISENOTSUPPORTED
Private Const NO_SPACE As Long = &H800401A1                 ' INPLACE_E_NOTOOLSPACE
Private Const USE_REGISTRY As Long = &H40000                ' OLE_S_USEREG

Private SiteTable(0 To 8) As LongLong       ' 0: IOleClientSite
Private SinkTable(0 To 7) As LongLong       ' 1: IAdviseSink
Private PlaceTable(0 To 14) As LongLong     ' 2: IOleInPlaceSite
Private FrameTable(0 To 14) As LongLong     ' 3: IOleInPlaceFrame
Private DataTable(0 To 11) As LongLong      ' IDataObject of what Copy puts on the clipboard
Private StreamTable(0 To 1) As LongLong     ' OLESTREAMVTBL
Private PerFormThread mHere As Boolean                    ' this thread is ready for them
Private PerFormThread GuestBar As LongLong                ' the menu bar of MenuFrame while an object's menus are in it,
Private PerFormThread GuestWindow As LongLong             ' the object's window, which gets the messages of those,
Private PerFormThread GuestOwn As LongLong                ' the form's MenuBar,
Private PerFormThread IsGuest As Boolean                  ' and whether the menu that opened last is the object's

' From the first container on. False: there is no OLE here.
Public Function BoxStart() As Boolean
    Dim k As Long, t As LongLong
    BoxStart = True
    If ProjectCarried Then
        If mHere Then Exit Function
        mHere = True
    Else
        If SiteTable(0) <> 0 Then Exit Function
    End If
    OleWindows
    For k = 0 To 3
        t = TableAt(k)
        MemLongLong(t) = AddressOf BsQuery: MemLongLong(t + 8) = AddressOf BsAddRef: MemLongLong(t + 16) = AddressOf BsRelease
    Next
    SiteTable(3) = AddressOf BsSave: SiteTable(4) = AddressOf BxNo3: SiteTable(5) = AddressOf BsContainer: SiteTable(6) = AddressOf BsShow
    SiteTable(7) = AddressOf BsWindow: SiteTable(8) = AddressOf BxNo
    SinkTable(3) = AddressOf BxFine2: SinkTable(4) = AddressOf BsView: SinkTable(5) = AddressOf BsRename: SinkTable(6) = AddressOf BsSaved
    SinkTable(7) = AddressOf BsClosed
    PlaceTable(3) = AddressOf BpWindow: PlaceTable(4) = AddressOf BxNo1: PlaceTable(5) = AddressOf BpMay: PlaceTable(6) = AddressOf BpIn
    PlaceTable(7) = AddressOf BpActive: PlaceTable(8) = AddressOf BpContext: PlaceTable(9) = AddressOf BxNo1: PlaceTable(10) = AddressOf BpIdle
    PlaceTable(11) = AddressOf BpOut: PlaceTable(12) = AddressOf BxFine: PlaceTable(13) = AddressOf BpUndo: PlaceTable(14) = AddressOf BpRect
    FrameTable(3) = AddressOf BfWindow: FrameTable(4) = AddressOf BxNo1: FrameTable(5) = AddressOf BfNoSpace: FrameTable(6) = AddressOf BfNoSpace
    FrameTable(7) = AddressOf BfSpace: FrameTable(8) = AddressOf BfActive: FrameTable(9) = AddressOf BfMenus: FrameTable(10) = AddressOf BfMenu
    FrameTable(11) = AddressOf BfNoMenus: FrameTable(12) = AddressOf BxFine1: FrameTable(13) = AddressOf BxFine1: FrameTable(14) = AddressOf BxFalse2
    DataTable(0) = AddressOf BdQuery: DataTable(1) = AddressOf BdAddRef: DataTable(2) = AddressOf BdRelease: DataTable(3) = AddressOf BdGet
    DataTable(4) = AddressOf BdHere: DataTable(5) = AddressOf BdAsk: DataTable(6) = AddressOf BdSame: DataTable(7) = AddressOf BdSet
    DataTable(8) = AddressOf BdList: DataTable(9) = AddressOf BdAdvise: DataTable(10) = AddressOf BdUnadvise: DataTable(11) = AddressOf BdAdvices
    StreamTable(0) = AddressOf OldGet: StreamTable(1) = AddressOf OldPut
    BoxProc = AddressOf BoxKey
End Function

Private Function TableAt(ByVal K As Long) As LongLong
    TableAt = Choose(K + 1, VarPtr(SiteTable(0)), VarPtr(SinkTable(0)), VarPtr(PlaceTable(0)), VarPtr(FrameTable(0)))
End Function

Private Function ObjectAt(ByVal At As LongLong) As Object
    If At = 0 Then Exit Function
    ObjAddRef At
    MemLongLong(VarPtr(ObjectAt)) = At
End Function

' The object at P as the interface whose IID begins with Lo, counted; 0: it does not have that.
Public Function BoxAs(ByVal P As LongLong, ByVal Lo As Long) As LongLong
    Dim g As Guid
    If P = 0 Then Exit Function
    g.Lo = Lo: g.Hi = TAIL
    If ComCall(P, 0, VarPtr(g), VarPtr(BoxAs)) < 0 Then BoxAs = 0
End Function

' ---------------------------------------------------------------- making an object
' What is a Long here is the HRESULT.

' The CLSID of a class that is registered.
Public Function BoxClassId(ByVal Class As String, ByVal Id As LongLong) As Boolean
    BoxClassId = CLSIDFromProgIDEx(StrPtr(Class), Id) >= 0
End Function

' What 1: a new one of the class Clsid. 2: from the file Text. 3: a link to that, or to Item in it. 4 and 5: from the data (an IDataObject)
' Source, embedded or linked. 6: the one in the storage Stg. Aspect: 1 its content is shown, 4 an icon.
Public Function BoxMake(ByVal What As Long, ByVal Text As String, ByVal Item As String, ByVal Clsid As LongLong, ByVal Source As LongLong, _
    ByVal Aspect As Long, ByVal Site As LongLong, ByVal Stg As LongLong, ByRef Obj As LongLong) As Long
    Dim g As Guid, none As Guid, f(0 To 3) As LongLong, fe As LongLong, out As LongLong, a As LongLong, b As LongLong, c As LongLong
    g.Lo = &H112: g.Hi = TAIL
    out = VarPtr(Obj)
    If Aspect <> 1 Then
        f(2) = &HFFFFFFFF00000000^ Or Aspect
        fe = VarPtr(f(0))
    End If
    Select Case What
    Case 1: BoxMake = MakeNew(Clsid, VarPtr(g), 1, fe, Site, Stg, out)                      ' OLERENDER_DRAW
    Case 2: BoxMake = OleCreateFromFile(VarPtr(none), StrPtr(Text), VarPtr(g), 1, fe, Site, Stg, out)
    Case 3
        If Item = "" Then BoxMake = OleCreateLinkToFile(StrPtr(Text), VarPtr(g), 1, fe, Site, Stg, out): GoTo Made
        BoxMake = CreateFileMoniker(StrPtr(Text), VarPtr(a))
        If BoxMake >= 0 Then BoxMake = CreateItemMoniker(StrPtr("!"), StrPtr(Item), VarPtr(b))
        If BoxMake >= 0 Then BoxMake = CreateGenericComposite(a, b, VarPtr(c))
        If BoxMake >= 0 Then BoxMake = OleCreateLink(c, VarPtr(g), 1, fe, Site, Stg, out)
        If a <> 0 Then ObjRelease a
        If b <> 0 Then ObjRelease b
        If c <> 0 Then ObjRelease c
    Case 4: BoxMake = OleCreateFromData(Source, VarPtr(g), 1, fe, Site, Stg, out)
    Case 5: BoxMake = OleCreateLinkFromData(Source, VarPtr(g), 1, fe, Site, Stg, out)
    Case 6: BoxMake = OleLoad(Stg, VarPtr(g), Site, out)
    End Select
Made:
    If BoxMake < 0 Then Obj = 0
End Function

' Obj is in a container now: its names there, and who is told of what happens to it. Gives the number for BoxPart.
Public Function BoxJoin(ByVal Obj As LongLong, ByVal Host As String, ByVal Doc As String, ByVal Aspect As Long, ByVal Site As LongLong) As Long
    Dim hr As Long, v As LongLong
    hr = ComCall(Obj, 5, StrPtr(Host), StrPtr(Doc))
    hr = OleSetContainedObject(Obj, 1)
    If ComCall(Obj, 19, Site + 16, VarPtr(BoxJoin)) < 0 Then BoxJoin = 0
    v = BoxAs(Obj, &H10D)
    If v <> 0 Then hr = ComCall(v, 7, Aspect, 0, Site + 16): ObjRelease v
End Function

' It leaves. What was not saved is lost.
Public Sub BoxPart(ByVal Obj As LongLong, ByVal Advice As Long, ByVal Aspect As Long)
    Dim hr As Long, v As LongLong
    v = BoxAs(Obj, &H10D)
    If v <> 0 Then hr = ComCall(v, 7, Aspect, 0, 0): ObjRelease v
    If Advice <> 0 Then hr = ComCall(Obj, 20, Advice)
    hr = ComCall(Obj, 6, 1)                                                 ' OLECLOSE_NOSAVE
    hr = ComCall(Obj, 3, 0)
    ObjRelease Obj
End Sub

Public Sub BoxNames(ByVal Obj As LongLong, ByVal Host As String, ByVal Doc As String)
    Dim hr As Long
    hr = ComCall(Obj, 5, StrPtr(Host), StrPtr(Doc))
End Sub

' ---------------------------------------------------------------- what an object is like

Private Function TextAt(ByVal P As LongLong) As String
    If P = 0 Then Exit Function
    TextAt = ComWide(P)
    CoTaskMemFree P
End Function

' Its ProgID, or its CLSID when it has none.
Public Function BoxClass(ByVal Obj As LongLong) As String
    Dim id As Guid, p As LongLong
    If ComCall(Obj, 15, VarPtr(id)) < 0 Then Exit Function
    If ProgIDFromCLSID(VarPtr(id), VarPtr(p)) >= 0 Then BoxClass = TextAt(p) Else BoxClass = Hosts.GuidText(VarPtr(id))
End Function

' Its size, in hundredths of a millimeter.
Public Function BoxExtent(ByVal Obj As LongLong, ByVal Aspect As Long, S() As Long) As Boolean
    Dim v As LongLong, hr As Long
    S(0) = 0: S(1) = 0
    v = BoxAs(Obj, &H127)
    If v <> 0 Then hr = ComCall(v, 9, Aspect, -1, 0, VarPtr(S(0))): ObjRelease v
    If v = 0 Or hr < 0 Or S(0) <= 0 Or S(1) <= 0 Then hr = ComCall(Obj, 18, Aspect, VarPtr(S(0)))
    BoxExtent = (hr >= 0 And S(0) > 0 And S(1) > 0)
End Function

' Its verbs: their names, numbers and flags for a menu. How many.
Public Function BoxVerbs(ByVal Obj As LongLong, Names() As String, Ids() As Long, Flags() As Long) As Long
    Dim e As LongLong, hr As Long, v(0 To 2) As LongLong, id As Guid, n As Long
    hr = ComCall(Obj, 12, VarPtr(e))
    If hr = USE_REGISTRY Then If ComCall(Obj, 15, VarPtr(id)) >= 0 Then hr = OleRegEnumVerbs(VarPtr(id), VarPtr(e))
    If hr < 0 Or e = 0 Then Exit Function
    Do While ComCall(e, 3, 1, VarPtr(v(0)), 0) = 0
        ' (only those for a container's menu; Windows' web browser fills the flags with garbage)
        If v(1) <> 0 And (MemLong(VarPtr(v(2)) + 4) And 2) <> 0 And (MemLong(VarPtr(v(2))) And &HFFFF0000) = 0 Then
            If n > UBound(Names) Then ReDim Preserve Names(0 To 2 * n), Ids(0 To 2 * n), Flags(0 To 2 * n)
            Names(n) = ComWide(v(1)): Ids(n) = MemLong(VarPtr(v(0))): Flags(n) = MemLong(VarPtr(v(2)))
            n = n + 1
        End If
        If v(1) <> 0 Then CoTaskMemFree v(1)
        v(1) = 0
    Loop
    ObjRelease e
    BoxVerbs = n
End Function

' The numbers of the formats that it gives (Direction 1) or takes (2). -1: it does not say.
Public Function BoxFormats(ByVal Obj As LongLong, ByVal Direction As Long, Codes() As Long) As Long
    Dim d As LongLong, e As LongLong, hr As Long, f(0 To 3) As LongLong, n As Long, id As Guid, k As Long, code As Long
    BoxFormats = -1
    d = BoxAs(Obj, &H10E)
    If d = 0 Then Exit Function
    hr = ComCall(d, 8, Direction, VarPtr(e))
    ObjRelease d
    If hr = USE_REGISTRY Then If ComCall(Obj, 15, VarPtr(id)) >= 0 Then hr = OleRegEnumFormatEtc(VarPtr(id), Direction, VarPtr(e))
    If hr < 0 Or e = 0 Then
        If Direction = 2 And hr <> E_NOTIMPL Then BoxFormats = 0
        Exit Function
    End If
    Do While ComCall(e, 3, 1, VarPtr(f(0)), 0) = 0
        If f(1) <> 0 Then CoTaskMemFree f(1)
        code = f(0) And 65535
        For k = 0 To n - 1
            If Codes(k) = code Then Exit For
        Next
        If k = n And code <> 0 Then
            If n > UBound(Codes) Then ReDim Preserve Codes(0 To 2 * n)
            Codes(n) = code
            n = n + 1
        End If
    Loop
    ObjRelease e
    BoxFormats = n
End Function

Private Function OwnFormats() As Variant
    OwnFormats = Array("", "CF_TEXT", "CF_BITMAP", "CF_METAFILEPICT", "CF_SYLK", "CF_DIF", "CF_TIFF", "CF_OEMTEXT", "CF_DIB", "CF_PALETTE", _
        "CF_PENDATA", "CF_RIFF", "CF_WAVE", "CF_UNICODETEXT", "CF_ENHMETAFILE", "CF_HDROP", "CF_LOCALE", "CF_DIBV5")
End Function

Public Function BoxFormatName(ByVal Code As Long) As String
    Dim v As Variant, b As String, n As Long
    v = OwnFormats()
    If Code >= 1 And Code <= 17 Then BoxFormatName = v(Code): Exit Function
    b = Space$(260)
    n = GetClipboardFormatNameW(Code, StrPtr(b), 260)
    If n > 0 Then BoxFormatName = Left$(b, n) Else BoxFormatName = "CF_" & Code
End Function

Public Function BoxFormatCode(ByVal Name As String) As Long
    Dim v As Variant, k As Long
    If Name = "" Then Exit Function
    v = OwnFormats()
    For k = 1 To 17
        If StrComp(v(k), Name, vbTextCompare) = 0 Then BoxFormatCode = k: Exit Function
    Next
    BoxFormatCode = RegisterClipboardFormatW(StrPtr(Name))
End Function

' ---------------------------------------------------------------- its data

' FORMATETC for the format Code, in the kind of thing that has it.
Private Sub Describe(F() As LongLong, ByVal Code As Long, ByVal Kind As Long)
    F(0) = Code: F(1) = 0
    F(2) = &HFFFFFFFF00000001^
    If Kind = 0 Then
        Select Case Code
        Case 2, 9: Kind = 16                                                ' TYMED_GDI
        Case 3: Kind = 32
        Case 14: Kind = 64
        Case Else: Kind = 1
        End Select
    End If
    F(3) = Kind
End Sub

' Gets the data in the format Code; M is a STGMEDIUM, which BoxDrop frees.
Public Function BoxData(ByVal Obj As LongLong, ByVal Code As Long, M() As LongLong) As Boolean
    Dim d As LongLong, f(0 To 3) As LongLong
    M(0) = 0
    d = BoxAs(Obj, &H10E)
    If d = 0 Then Exit Function
    Describe f, Code, 0
    BoxData = ComCall(d, 3, VarPtr(f(0)), VarPtr(M(0))) = 0
    ObjRelease d
    If Not BoxData Then M(0) = 0
End Function

Public Sub BoxDrop(M() As LongLong)
    If M(0) <> 0 Then ReleaseStgMedium VarPtr(M(0)): M(0) = 0
End Sub

' It gets the data in the memory or the picture Handle, which stays the caller's.
Public Function BoxGive(ByVal Obj As LongLong, ByVal Code As Long, ByVal Handle As LongLong) As Long
    Dim d As LongLong, f(0 To 3) As LongLong, m(0 To 2) As LongLong
    BoxGive = NO_FORMAT
    d = BoxAs(Obj, &H10E)
    If d = 0 Then Exit Function
    Describe f, Code, 0
    m(0) = f(3): m(1) = Handle
    BoxGive = ComCall(d, 7, VarPtr(f(0)), VarPtr(m(0)), 0)
    ObjRelease d
End Function

' A text in the memory H, in the encoding of the format Code.
Public Function BoxTextIn(ByVal H As LongLong, ByVal Code As Long) As String
    Dim p As LongLong, b() As Byte, n As LongLong, k As LongLong
    p = GlobalLock(H)
    If p = 0 Then Exit Function
    n = GlobalSize(H)
    If Code = 13 Then
        BoxTextIn = ComWide(p)
    ElseIf n > 0 Then
        Do While k < n
            If MemByte(p + k) = 0 Then Exit Do
            k = k + 1
        Loop
        If k > 0 Then ReDim b(0 To k - 1): MemCopy VarPtr(b(0)), p, k: BoxTextIn = StrConv(b, vbUnicode)
    End If
    n = GlobalUnlock(H)
End Function

Public Function BoxGiveText(ByVal Obj As LongLong, ByVal Code As Long, ByVal Text As String) As Long
    Dim h As LongLong, p As LongLong, b() As Byte, n As Long
    If Code = 13 Then b = Text & vbNullChar Else b = StrConv(Text & vbNullChar, vbFromUnicode)
    n = UBound(b) + 1
    h = GlobalAlloc(&H42, n)
    p = GlobalLock(h)
    MemCopy p, VarPtr(b(0)), n
    n = GlobalUnlock(h)
    BoxGiveText = BoxGive(Obj, Code, h)
    p = GlobalFree(h)
End Function

' ---------------------------------------------------------------- running it

Public Function BoxRuns(ByVal Obj As LongLong) As Boolean
    BoxRuns = OleIsRunning(Obj) <> 0
End Function

Public Function BoxRun(ByVal Obj As LongLong) As Long
    BoxRun = OleRun(Obj)
End Function

' Its IDispatch, or Nothing.
Public Function BoxObject(ByVal Obj As LongLong) As Object
    Dim p As LongLong, hr As Long
    p = BoxAs(Obj, &H20400)
    If p = 0 Then hr = OleRun(Obj): If hr >= 0 Then p = BoxAs(Obj, &H20400)
    MemLongLong(VarPtr(BoxObject)) = p
End Function

' ---------------------------------------------------------------- drawing it

Public Function BoxDraw(ByVal Obj As LongLong, ByVal Aspect As Long, ByVal Dc As LongLong, R() As Long, ByVal Whole As LongLong) As Long
    Dim v As LongLong
    v = BoxAs(Obj, &H10D)
    If v = 0 Then BoxDraw = E_NOINTERFACE: Exit Function
    BoxDraw = ComCall(v, 3, Aspect, -1, 0, 0, 0, Dc, VarPtr(R(0)), Whole, 0, 0)
    ObjRelease v
End Function

' A new metafile of Wide x High pixels, to draw in; and its picture.
Public Function BoxSheet(ByVal Wide As Long, ByVal High As Long) As LongLong
    Dim k As Long
    BoxSheet = CreateMetaFileW(0)
    k = SetMapMode(BoxSheet, 8)                                             ' MM_ANISOTROPIC
    k = SetWindowOrgEx(BoxSheet, 0, 0, 0)
    k = SetWindowExtEx(BoxSheet, Wide, High, 0)
End Function

Private Function SheetBytes(ByVal Dc As LongLong, B() As Byte, ByVal Front As Long) As Long
    Dim h As LongLong, k As Long
    h = CloseMetaFile(Dc)
    SheetBytes = GetMetaFileBitsEx(h, 0, 0)
    ReDim B(0 To Front + SheetBytes - 1)
    k = GetMetaFileBitsEx(h, SheetBytes, VarPtr(B(Front)))
    k = DeleteMetaFile(h)
End Function

Public Function BoxPicture(ByVal Dc As LongLong, ByVal Wide As Long, ByVal High As Long) As StdPicture
    Dim b() As Byte, p As LongLong, k As Long, x As Long
    k = SheetBytes(Dc, b, 22)
    p = VarPtr(b(0))
    MemLong(p) = &H9AC6CDD7
    MemInteger(p + 10) = Wide: MemInteger(p + 12) = High: MemInteger(p + 14) = ScreenDpi()
    For k = 0 To 18 Step 2: x = x Xor MemInteger(p + k): Next
    MemInteger(p + 20) = x And 65535
    Set BoxPicture = PictureOf(p, UBound(b) + 1, 0, 0, 0)
End Function

' ---------------------------------------------------------------- its bytes

Public Function BoxStorage() As LongLong
    BoxStorage = OleAut.OleStorage(0, 0)
End Function

' It saves itself in the storage Stg, which it was made in.
Public Function BoxKeep(ByVal Obj As LongLong, ByVal Stg As LongLong) As Long
    Dim p As LongLong
    BoxKeep = E_NOINTERFACE
    p = BoxAs(Obj, &H10A)
    If p = 0 Then Exit Function
    BoxKeep = OleSave(p, Stg, 1)
    If BoxKeep >= 0 Then BoxKeep = ComCall(p, 8, 0): BoxKeep = ComCall(Stg, 9, 0)
    ObjRelease p
End Function

' A copy of it in a new storage. Bytes: what that is kept in, counted.
Private Function CopyOf(ByVal Obj As LongLong, ByRef Stg As LongLong, ByRef Bytes As LongLong) As Long
    Dim p As LongLong, hr As Long
    CopyOf = E_NOINTERFACE
    p = BoxAs(Obj, &H10A)
    If p = 0 Then Exit Function
    CopyOf = CreateILockBytesOnHGlobal(0, 1, VarPtr(Bytes))
    If CopyOf >= 0 Then CopyOf = StgCreateDocfileOnILockBytes(Bytes, &H1012, 0, VarPtr(Stg))
    If CopyOf >= 0 Then
        CopyOf = OleSave(p, Stg, 0)
        hr = ComCall(p, 8, 0)
        If CopyOf >= 0 Then CopyOf = ComCall(Stg, 9, 0)
    End If
    ObjRelease p
    If CopyOf >= 0 Then Exit Function
    If Stg <> 0 Then ObjRelease Stg: Stg = 0
    If Bytes <> 0 Then ObjRelease Bytes: Bytes = 0
End Function

' Its file, of OLE's or (Old) as OLE 1 wrote it, from B(Front) on.
Public Function BoxBytes(ByVal Obj As LongLong, ByVal Old As Boolean, ByVal Front As Long, B() As Byte) As Long
    Dim s As LongLong, l As LongLong, st(0 To 9) As LongLong, k As Long, m(0 To 4) As LongLong
    BoxBytes = CopyOf(Obj, s, l)
    If BoxBytes < 0 Then Exit Function
    If Old Then
        m(0) = VarPtr(StreamTable(0))
        BoxBytes = OleConvertIStorageToOLESTREAM(s, VarPtr(m(0)))
        If BoxBytes >= 0 Then ReDim B(0 To Front + m(3) - 1): MemCopy VarPtr(B(Front)), m(1), m(3)
        If m(1) <> 0 Then MemFree m(1)
    Else
        BoxBytes = ComCall(l, 9, VarPtr(st(0)), 1)
        If BoxBytes >= 0 Then ReDim B(0 To Front + st(2) - 1): BoxBytes = ComCall(l, 3, 0, VarPtr(B(Front)), CLng(st(2)), VarPtr(k))
    End If
    ObjRelease s
    ObjRelease l
End Function

' OLE 1's stream: +0 its table, +8 the bytes, +16 how many there is room for, +24 the place.
Public Function OldGet(ByVal This As LongLong, ByVal Out As LongLong, ByVal N As Long) As Long
    If MemLongLong(This + 24) + N > MemLongLong(This + 16) Then N = MemLongLong(This + 16) - MemLongLong(This + 24)
    MemCopy Out, MemLongLong(This + 8) + MemLongLong(This + 24), N
    MemLongLong(This + 24) = MemLongLong(This + 24) + N
    OldGet = N
End Function

Public Function OldPut(ByVal This As LongLong, ByVal From As LongLong, ByVal N As Long) As Long
    Dim p As LongLong, room As LongLong
    room = MemLongLong(This + 16)
    If MemLongLong(This + 24) + N > room Then
        room = 2 * (MemLongLong(This + 24) + N)
        p = MemAlloc(room)
        If MemLongLong(This + 8) <> 0 Then MemCopy p, MemLongLong(This + 8), MemLongLong(This + 24): MemFree MemLongLong(This + 8)
        MemLongLong(This + 8) = p
        MemLongLong(This + 16) = room
    End If
    MemCopy MemLongLong(This + 8) + MemLongLong(This + 24), From, N
    MemLongLong(This + 24) = MemLongLong(This + 24) + N
    OldPut = N
End Function

' The storage with the object in the N bytes at P: a file of OLE's, or (Old) OLE 1's. Used: how many bytes were read of the latter. 0: none.
Public Function BoxOpen(ByVal P As LongLong, ByVal N As LongLong, ByVal Old As Boolean, ByRef Used As LongLong, ByRef Hr As Long) As LongLong
    Dim m(0 To 4) As LongLong
    If Not Old Then
        BoxOpen = OleAut.OleStorage(P, N)
        Used = N
        If BoxOpen = 0 Then Hr = &H800300FB                                 ' STG_E_INVALIDHEADER
        Exit Function
    End If
    m(0) = VarPtr(StreamTable(0)): m(1) = P: m(2) = N
    BoxOpen = OleAut.OleStorage(0, 0)
    Hr = OleConvertOLESTREAMToIStorage(VarPtr(m(0)), BoxOpen, 0)
    Used = m(3)
    If Hr < 0 Then ObjRelease BoxOpen: BoxOpen = 0
End Function

Public Function BoxTime() As LongLong
    GetSystemTimeAsFileTime VarPtr(BoxTime)
End Function

' ---------------------------------------------------------------- links

Public Function BoxIsLink(ByVal Obj As LongLong) As Boolean
    Dim p As LongLong
    p = BoxAs(Obj, &H11D)
    If p <> 0 Then BoxIsLink = True: ObjRelease p
End Function

' How it gets new data: 1 always, 3 when it is told to.
Public Sub BoxLinkHow(ByVal Obj As LongLong, ByVal How As Long)
    Dim p As LongLong, hr As Long
    p = BoxAs(Obj, &H11D)
    If p <> 0 Then hr = ComCall(p, 3, How): ObjRelease p
End Sub

Public Function BoxLinkName(ByVal Obj As LongLong) As String
    Dim p As LongLong, s As LongLong
    p = BoxAs(Obj, &H11D)
    If p = 0 Then Exit Function
    If ComCall(p, 8, VarPtr(s)) >= 0 Then BoxLinkName = TextAt(s)
    ObjRelease p
End Function

' ---------------------------------------------------------------- the clipboard

' What is on it (an IDataObject, counted).
' Another program has the Clipboard open (CLIPBRD_E_CANT_OPEN): try again, for up to a second.
Private Function HeldByOther(ByVal Hr As Long, ByRef Tries As Long) As Boolean
    If Hr <> &H800401D0 Or Tries >= 100 Then Exit Function
    Tries = Tries + 1
    Sleep 10
    HeldByOther = True
End Function

Public Function BoxClip() As LongLong
    Dim hr As Long, k As Long
    Do
        hr = OleGetClipboard(VarPtr(BoxClip))
    Loop While HeldByOther(hr, k)
    If hr < 0 Then BoxClip = 0
End Function

' What can be made of the data Source: 1 an embedded object, 2 a link, 3 both.
Public Function BoxOffer(ByVal Source As LongLong) As Long
    If Source = 0 Then Exit Function
    If OleQueryCreateFromData(Source) = 0 Then BoxOffer = 1
    If OleQueryLinkFromData(Source) = 0 Then BoxOffer = BoxOffer Or 2
End Function

' Obj goes to the clipboard, with the picture that Dc (BoxSheet) has of it.
Public Function BoxCopy(ByVal Obj As LongLong, ByVal Aspect As Long, S() As Long, ByVal Dc As LongLong) As Long
    Dim stg As LongLong, l As LongLong, d As LongLong, h As LongLong, p As LongLong, b() As Byte, k As Long, t As LongLong, nm As String, id As Guid
    k = SheetBytes(Dc, b, 0)
    BoxCopy = CopyOf(Obj, stg, l)
    If BoxCopy < 0 Then Exit Function
    d = MemAlloc(24 + 3 * 24)
    MemLongLong(d) = VarPtr(DataTable(0))
    MemLongLong(d + 8) = 1
    MemLongLong(d + 16) = 3
    ' the object
    MemLongLong(d + 24) = RegisterClipboardFormatW(StrPtr("Embedded Object")): MemLongLong(d + 32) = 8: MemLongLong(d + 40) = stg
    ' OBJECTDESCRIPTOR, with the name of its kind behind it
    If ComCall(Obj, 16, 1, VarPtr(t)) >= 0 Then nm = TextAt(t)
    If nm = "" Then nm = BoxClass(Obj)
    k = LenB(nm) + 2
    h = GlobalAlloc(&H42, 52 + 2 * k)
    p = GlobalLock(h)
    MemLong(p) = 52 + 2 * k
    If ComCall(Obj, 15, VarPtr(id)) >= 0 Then MemCopy p + 4, VarPtr(id), 16
    MemLong(p + 20) = Aspect
    MemLong(p + 24) = S(0): MemLong(p + 28) = S(1)
    If ComCall(Obj, 22, Aspect, VarPtr(t)) >= 0 Then MemLong(p + 40) = MemLong(VarPtr(t))
    MemLong(p + 44) = 52: MemLong(p + 48) = 52 + k
    MemCopy p + 52, StrPtr(nm & ""), k
    MemCopy p + 52 + k, StrPtr(nm & ""), k
    k = GlobalUnlock(h)
    MemLongLong(d + 48) = RegisterClipboardFormatW(StrPtr("Object Descriptor")): MemLongLong(d + 56) = 1: MemLongLong(d + 64) = h
    ' METAFILEPICT
    h = GlobalAlloc(&H42, 24)
    p = GlobalLock(h)
    MemLong(p) = 8: MemLong(p + 4) = S(0): MemLong(p + 8) = S(1)
    MemLongLong(p + 16) = SetMetaFileBitsEx(UBound(b) + 1, VarPtr(b(0)))
    k = GlobalUnlock(h)
    MemLongLong(d + 72) = 3: MemLongLong(d + 80) = 32: MemLongLong(d + 88) = h
    k = 0
    Do
        BoxCopy = OleSetClipboard(d)
        If BoxCopy >= 0 Then BoxCopy = OleFlushClipboard()
    Loop While HeldByOther(BoxCopy, k)
    k = BdRelease(d)
    ObjRelease l
End Function

' ---- IDataObject. +0 its table, +8 its count, +16 how many formats, then for each: the format, the kind of thing (TYMED), the thing.

Private Function EntryOf(ByVal This As LongLong, ByVal F As LongLong) As LongLong
    Dim k As Long, e As LongLong
    For k = 0 To MemLongLong(This + 16) - 1
        e = This + 24 + 24 * k
        If (MemInteger(F) And 65535) = MemLongLong(e) And (MemLong(F + 24) And MemLongLong(e + 8)) <> 0 Then EntryOf = e: Exit Function
    Next
End Function

Public Function BdQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim k As Long
    MemLongLong(Out) = 0
    BdQuery = E_NOINTERFACE
    If MemLongLong(Iid + 8) <> TAIL Or (MemLongLong(Iid) <> 0 And MemLongLong(Iid) <> &H10E) Then Exit Function
    MemLongLong(Out) = This
    k = BdAddRef(This)
    BdQuery = 0
End Function

Public Function BdAddRef(ByVal This As LongLong) As Long
    BdAddRef = AtomicAdd(MemLongLong(This + 8), 1)
End Function

Public Function BdRelease(ByVal This As LongLong) As Long
    Dim k As Long, m(0 To 2) As LongLong
    BdRelease = AtomicAdd(MemLongLong(This + 8), -1)
    If BdRelease > 0 Then Exit Function
    For k = 0 To MemLongLong(This + 16) - 1
        m(0) = MemLongLong(This + 32 + 24 * k): m(1) = MemLongLong(This + 40 + 24 * k)
        ReleaseStgMedium VarPtr(m(0))
    Next
    MemFree This
End Function

Public Function BdGet(ByVal This As LongLong, ByVal F As LongLong, ByVal M As LongLong) As Long
    Dim e As LongLong, s As LongLong
    MemZero M, 24
    e = EntryOf(This, F)
    BdGet = NO_FORMAT
    If e = 0 Then Exit Function
    If MemLongLong(e + 8) = 8 Then
        s = OleAut.OleStorage(0, 0)
        If s <> 0 Then If ComCall(MemLongLong(e + 16), 7, 0, 0, 0, s) < 0 Then ObjRelease s: s = 0
    Else
        s = OleDuplicateData(MemLongLong(e + 16), MemInteger(e), 0)
    End If
    If s = 0 Then BdGet = E_FAIL: Exit Function
    MemLongLong(M) = MemLongLong(e + 8)
    MemLongLong(M + 8) = s
    BdGet = 0
End Function

Public Function BdHere(ByVal This As LongLong, ByVal F As LongLong, ByVal M As LongLong) As Long
    Dim e As LongLong
    e = EntryOf(This, F)
    BdHere = NO_FORMAT
    If e = 0 Then Exit Function
    If MemLongLong(e + 8) = 8 And MemLong(M) = 8 Then BdHere = ComCall(MemLongLong(e + 16), 7, 0, 0, 0, MemLongLong(M + 8))
End Function

Public Function BdAsk(ByVal This As LongLong, ByVal F As LongLong) As Long
    If EntryOf(This, F) = 0 Then BdAsk = NO_FORMAT
End Function

Public Function BdSame(ByVal This As LongLong, ByVal F As LongLong, ByVal Out As LongLong) As Long
    MemCopy Out, F, 32
    MemLongLong(Out + 8) = 0
    BdSame = &H40130                                                        ' DATA_S_SAMEFORMATETC
End Function

Public Function BdSet(ByVal This As LongLong, ByVal F As LongLong, ByVal M As LongLong, ByVal Takes As Long) As Long
    BdSet = E_NOTIMPL
End Function

Public Function BdList(ByVal This As LongLong, ByVal Direction As Long, ByVal Out As LongLong) As Long
    Dim f(0 To 11) As LongLong, one(0 To 3) As LongLong, k As Long
    MemLongLong(Out) = 0
    BdList = E_NOTIMPL
    If Direction <> 1 Then Exit Function
    For k = 0 To 2
        Describe one, CLng(MemLongLong(This + 24 + 24 * k)), CLng(MemLongLong(This + 32 + 24 * k))
        MemCopy VarPtr(f(4 * k)), VarPtr(one(0)), 32
    Next
    BdList = SHCreateStdEnumFmtEtc(3, VarPtr(f(0)), Out)
End Function

Public Function BdAdvise(ByVal This As LongLong, ByVal F As LongLong, ByVal How As Long, ByVal Sink As LongLong, ByVal Out As LongLong) As Long
    BdAdvise = NO_ADVICE
End Function

Public Function BdUnadvise(ByVal This As LongLong, ByVal Which As Long) As Long
    BdUnadvise = NO_ADVICE
End Function

Public Function BdAdvices(ByVal This As LongLong, ByVal Out As LongLong) As Long
    BdAdvices = NO_ADVICE
End Function

' ---------------------------------------------------------------- Windows' two dialogs

' Insert Object. 0: nothing was chosen; 1 a new object of the class Id, 2 from the file File, 3 a link to it. Kinds: what is allowed (1 embedded,
' 0 linked, 2 both). IsIcon: it is to be shown as one.
Public Function BoxInsertDialog(ByVal Owner As LongLong, ByVal Kinds As Long, ByVal Id As LongLong, ByRef File As String, ByRef IsIcon As Boolean) As Long
    Dim d(0 To 21) As LongLong, p As LongLong, f As String, flags As Long, n As Long
    p = VarPtr(d(0))
    f = String$(260, vbNullChar)
    flags = &H200 Or IIf(Kinds = 0, 4 Or 8, 2) Or IIf(Kinds = 1, &H100, 0)  ' IOF_VERIFYSERVERSEXIST, SELECTCREATEFROMFILE, CHECKLINK, SELECTCREATENEW, DISABLELINK
    MemLong(p) = 176: MemLong(p + 4) = flags
    d(1) = Owner
    d(10) = StrPtr(f): MemLong(p + 88) = 260
    n = OleUIInsertObjectW(p)
    If n > 2 Then BoxInsertDialog = -n                                      ' (1: OLEUI_OK, 2: OLEUI_CANCEL)
    If n <> 1 Then Exit Function
    flags = MemLong(p + 4)
    If d(21) <> 0 Then FreeIcon d(21)
    IsIcon = (flags And 16) <> 0
    n = InStr(f, vbNullChar)
    File = ""                                                               ' (for a new object the dialog leaves its folder in f)
    If (flags And 2) = 0 Then File = Left$(f, n - 1)
    If (flags And 2) <> 0 Then
        MemCopy Id, p + 64, 16
        BoxInsertDialog = 1
    Else
        BoxInsertDialog = IIf((flags And 8) <> 0, 3, 2)
    End If
End Function

' The picture of an icon that a dialog made (the control makes its own).
Private Sub FreeIcon(ByVal H As LongLong)
    Dim p As LongLong, k As Long
    p = GlobalLock(H)
    If p <> 0 Then k = DeleteMetaFile(MemLongLong(p + 16)): k = GlobalUnlock(H)
    p = GlobalFree(H)
End Sub

' Paste Special. 0: nothing was chosen; 1 an embedded object, 2 a link.
Public Function BoxPasteDialog(ByVal Owner As LongLong, ByVal Source As LongLong, ByVal Kinds As Long, ByRef IsIcon As Boolean) As Long
    Dim d(0 To 16) As LongLong, e(0 To 20) As LongLong, f(0 To 3) As LongLong, p As LongLong, k As Long, n As Long, links(0 To 0) As Long, s As String, nm As String
    s = "%s": links(0) = RegisterClipboardFormatW(StrPtr("Link Source"))
    For k = 0 To 2
        If k < 2 And Kinds <> 0 Or k = 2 And Kinds <> 1 Then
            nm = Choose(k + 1, "Embedded Object", "Embed Source", "Link Source")
            Describe f, RegisterClipboardFormatW(StrPtr(nm)), IIf(k = 2, 4, 8)
            MemCopy VarPtr(e(7 * n)), VarPtr(f(0)), 32
            e(7 * n + 4) = StrPtr(s): e(7 * n + 5) = StrPtr(s)
            e(7 * n + 6) = 2048 Or IIf(k = 2, 1, 512)                       ' OLEUIPASTE_ENABLEICON, LINKTYPE1, PASTE
            n = n + 1
        End If
    Next
    p = VarPtr(d(0))
    MemLong(p) = 136: MemLong(p + 4) = IIf(Kinds = 0, 4, 2)                 ' PSF_SELECTPASTELINK, PSF_SELECTPASTE
    d(1) = Owner
    d(8) = Source
    d(9) = VarPtr(e(0)): MemLong(p + 80) = n
    d(11) = VarPtr(links(0)): MemLong(p + 96) = 1
    If OleUIPasteSpecialW(p) <> 1 Then Exit Function
    If d(15) <> 0 Then FreeIcon d(15)
    IsIcon = (MemLong(p + 4) And 8) <> 0
    BoxPasteDialog = IIf(MemLong(p + 116) <> 0, 2, 1)
End Function

' ---------------------------------------------------------------- the keys

' The container whose object has the window at hWnd, or Nothing.
Private Function BoxAround(ByVal hWnd As LongLong) As OLE
    Dim v As Visual, h As LongLong
    h = hWnd
    Do While h <> 0
        Set v = VisualOf(h)
        If Not v Is Nothing Then
            If h <> hWnd Then If TypeOf v Is OLE Then Set BoxAround = v
            Exit Function
        End If
        h = Win32.GetParent(h)
    Loop
End Function

' As Hosts.HostKey, for what is in a container.
Public Function BoxKey(ByVal Msg As LongLong, ByVal Window As LongLong) As Long
    Dim c As OLE
    If Msg = 0 Then
        Set c = BoxAround(Win32.GetFocus())
        If Not c Is Nothing Then c.FocusIn
        Exit Function
    End If
    If MemLong(Msg + 8) < 256 Or MemLong(Msg + 8) > 264 Then Exit Function
    Set c = BoxAround(MemLongLong(Msg))
    If c Is Nothing Then Exit Function
    If c.TakesKey(Msg) Then BoxKey = 1 Else MemLongLong(Window) = c.Handle
End Function

' ---------------------------------------------------------------- the site

Public Function BoxSite(ByVal Owner As LongLong) As LongLong
    Dim p As LongLong, k As Long
    p = MemAlloc(80)
    MemLongLong(p) = 1
    MemLongLong(p + 8) = Owner
    For k = 0 To 3
        MemLongLong(p + 16 + 16 * k) = TableAt(k)
        MemLongLong(p + 24 + 16 * k) = k
    Next
    BoxSite = p + 16
End Function

Public Sub BoxSiteEnd(ByVal Site As LongLong)
    Dim k As Long
    If Site = 0 Then Exit Sub
    MemLongLong(Site - 8) = 0
    k = BsRelease(Site)
End Sub

Private Function BlockOf(ByVal This As LongLong) As LongLong
    BlockOf = This - 16 - 16 * MemLongLong(This + 8)
End Function

' The control, or Nothing when that has let go.
Private Function Mine(ByVal This As LongLong) As OLE
    Set Mine = ObjectAt(MemLongLong(BlockOf(This) + 8))
End Function

Public Function BsAddRef(ByVal This As LongLong) As Long
    BsAddRef = AtomicAdd(MemLongLong(BlockOf(This)), 1)
End Function

Public Function BsRelease(ByVal This As LongLong) As Long
    Dim p As LongLong
    p = BlockOf(This)
    BsRelease = AtomicAdd(MemLongLong(p), -1)
    If BsRelease = 0 Then MemFree p
End Function

Public Function BsQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim k As Long
    MemLongLong(Out) = 0
    k = -1
    If MemLongLong(Iid + 8) = TAIL Then
        Select Case MemLongLong(Iid)
        Case 0, &H118: k = 0
        Case &H10F: k = 1
        Case &H114, &H119: k = 2
        Case &H115, &H116: k = 3
        End Select
    End If
    If k < 0 Then BsQuery = E_NOINTERFACE: Exit Function
    MemLongLong(Out) = BlockOf(This) + 16 + 16 * k
    k = BsAddRef(This)
End Function

' ---- what is not there, and what always goes well, by the number of arguments

Public Function BxNo(ByVal This As LongLong) As Long
    BxNo = E_NOTIMPL
End Function

Public Function BxNo1(ByVal This As LongLong, ByVal A As LongLong) As Long
    BxNo1 = E_NOTIMPL
End Function

Public Function BxNo3(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    BxNo3 = E_NOTIMPL
End Function

Public Function BxFine(ByVal This As LongLong) As Long
End Function

Public Function BxFine1(ByVal This As LongLong, ByVal A As LongLong) As Long
End Function

Public Function BxFine2(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
End Function

Public Function BxFalse2(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    BxFalse2 = 1
End Function

' ---- IOleClientSite

Public Function BsSave(ByVal This As LongLong) As Long
    Dim c As OLE
    Set c = Mine(This)
    If c Is Nothing Then BsSave = E_FAIL Else BsSave = c.Keep1()
End Function

Public Function BsContainer(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    BsContainer = E_NOINTERFACE
End Function

' The user is to see the object: its form comes to the front.
Public Function BsShow(ByVal This As LongLong) As Long
End Function

Public Function BsWindow(ByVal This As LongLong, ByVal IsOpen As Long) As Long
    Dim c As OLE
    Set c = Mine(This)
    If Not c Is Nothing Then c.NowOpen IsOpen <> 0
End Function

' ---- IAdviseSink

Private Sub Tell1(ByVal This As LongLong, ByVal Code As Long)
    Dim c As OLE
    Set c = Mine(This)
    If Not c Is Nothing Then c.Told Code
End Sub

Public Function BsView(ByVal This As LongLong, ByVal Aspect As Long, ByVal Index As Long) As Long
    Tell1 This, 0
End Function

Public Function BsRename(ByVal This As LongLong, ByVal Moniker As LongLong) As Long
    Tell1 This, 3
End Function

Public Function BsSaved(ByVal This As LongLong) As Long
    Tell1 This, 1
End Function

Public Function BsClosed(ByVal This As LongLong) As Long
    Tell1 This, 2
End Function

' ---- IOleInPlaceSite

Public Function BpWindow(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim c As OLE
    MemLongLong(Out) = 0
    Set c = Mine(This)
    If Not c Is Nothing Then MemLongLong(Out) = c.Handle
    If MemLongLong(Out) = 0 Then BpWindow = E_FAIL
End Function

Public Function BpMay(ByVal This As LongLong) As Long
    Dim c As OLE
    BpMay = 1
    Set c = Mine(This)
    If Not c Is Nothing Then If c.MayBeInPlace Then BpMay = 0
End Function

Public Function BpIn(ByVal This As LongLong) As Long
    Dim c As OLE
    Set c = Mine(This)
    If Not c Is Nothing Then c.NowInPlace True
End Function

Public Function BpOut(ByVal This As LongLong) As Long
    Dim c As OLE
    Set c = Mine(This)
    If Not c Is Nothing Then c.NowInPlace False
End Function

Public Function BpActive(ByVal This As LongLong) As Long
    Dim c As OLE
    Set c = Mine(This)
    If Not c Is Nothing Then c.FocusIn
End Function

Public Function BpIdle(ByVal This As LongLong, ByVal CanUndo As Long) As Long
    Dim b As MenuBar
    Set b = BarFor(This)
    If Not b Is Nothing Then OwnMenus FrameOf(Mine(This)), b
End Function

Public Function BpUndo(ByVal This As LongLong) As Long
    Dim c As OLE
    Set c = Mine(This)
    If Not c Is Nothing Then c.LeavePlace
End Function

Private Function FrameOf(ByVal C As OLE) As LongLong
    Dim f As Form
    Set f = C.FormOf()
    If Not f Is Nothing Then FrameOf = f.RealForm().Handle
End Function

Public Function BpContext(ByVal This As LongLong, ByVal Frame As LongLong, ByVal Doc As LongLong, ByVal Place As LongLong, ByVal Clip As LongLong, _
    ByVal Info As LongLong) As Long
    Dim c As OLE, p As LongLong, k As Long, r(0 To 3) As Long, q(0 To 3) As Long
    Set c = Mine(This)
    If c Is Nothing Then BpContext = E_FAIL: Exit Function
    p = BlockOf(This) + 16 + 48
    k = BsAddRef(p)
    MemLongLong(Frame) = p
    MemLongLong(Doc) = 0
    c.PutRects r, q
    MemCopy Place, VarPtr(r(0)), 16
    MemCopy Clip, VarPtr(q(0)), 16
    MemLong(Info + 4) = 0
    MemLongLong(Info + 8) = FrameOf(c)
    MemLongLong(Info + 16) = 0
    MemLong(Info + 24) = 0
End Function

Public Function BpRect(ByVal This As LongLong, ByVal R As LongLong) As Long
    Dim c As OLE
    Set c = Mine(This)
    If c Is Nothing Or R = 0 Then BpRect = E_FAIL: Exit Function
    On Error GoTo Failed
    c.WantsPlace R
    Exit Function
Failed:
    ErrClear
    BpRect = E_FAIL
End Function

' ---- IOleInPlaceFrame (an object finds no room for toolbars here)

Public Function BfWindow(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim c As OLE
    MemLongLong(Out) = 0
    Set c = Mine(This)
    If Not c Is Nothing Then MemLongLong(Out) = FrameOf(c)
    If MemLongLong(Out) = 0 Then BfWindow = E_FAIL
End Function

Public Function BfNoSpace(ByVal This As LongLong, ByVal R As LongLong) As Long
    BfNoSpace = NO_SPACE
End Function

Public Function BfSpace(ByVal This As LongLong, ByVal R As LongLong) As Long
    If R = 0 Then Exit Function
    If MemLongLong(R) <> 0 Or MemLongLong(R + 8) <> 0 Then BfSpace = NO_SPACE
End Function

Public Function BfActive(ByVal This As LongLong, ByVal Active As LongLong, ByVal Name As LongLong) As Long
    Dim c As OLE
    Set c = Mine(This)
    If Not c Is Nothing Then c.TakeActive Active
End Function

' The menu bar of the form while the object is active: the form's own menus that stay (NegotiatePosition), and the object's.
Private Function BarFor(ByVal This As LongLong) As MenuBar
    Dim c As OLE, f As Form
    Set c = Mine(This)
    If c Is Nothing Then Exit Function
    Set f = c.FormOf()
    If f Is Nothing Then Exit Function
    If f.SharesMenus Then Set BarFor = f.Menus
End Function

Public Function BfMenus(ByVal This As LongLong, ByVal Shared1 As LongLong, ByVal Widths As LongLong) As Long
    Dim b As MenuBar, g As Long, i As Long, m As Menu, n As Long, at As Long
    For g = 0 To 4 Step 2: MemLong(Widths + 4 * g) = 0: Next
    Set b = BarFor(This)
    If b Is Nothing Then Exit Function
    For g = 1 To 3
        n = 0
        For i = 0 To b.Top.Count - 1
            Set m = b.Top.Item(i)
            If m.PlaceAmong = g And m.OwnShown And Not m.Row Is Nothing Then
                AddMenu Shared1, at, m
                at = at + 1: n = n + 1
            End If
        Next
        MemLong(Widths + 8 * (g - 1)) = n                                   ' (the groups 0, 2 and 4 are the container's)
    Next
End Function

Private Sub AddMenu(ByVal Into As LongLong, ByVal At As Long, ByVal M As Menu)
    Dim i(0 To 9) As LongLong, s As String
    s = M.ShownText & ""
    MemLong(VarPtr(i(0))) = 80                                              ' MENUITEMINFO
    MemLong(VarPtr(i(0)) + 4) = &H45                                        ' MIIM_STATE, MIIM_SUBMENU, MIIM_STRING
    If Not M.IsOn Then MemLong(VarPtr(i(0)) + 12) = 3
    i(3) = M.Row.Handle
    i(7) = StrPtr(s)
    MemLong(VarPtr(i(8))) = Len(s)
    Win32.InsertMenuItemW Into, At, 1, VarPtr(i(0))
End Sub

Public Function BfNoMenus(ByVal This As LongLong, ByVal Shared1 As LongLong) As Long
    Dim b As MenuBar, i As Long, k As Long, h As LongLong
    Set b = BarFor(This)
    If b Is Nothing Then Exit Function
    For k = Win32.GetMenuItemCount(Shared1) - 1 To 0 Step -1
        h = Win32.GetSubMenu(Shared1, k)
        For i = 0 To b.Top.Count - 1
            If Not b.Top.Item(i).Row Is Nothing Then If b.Top.Item(i).Row.Handle = h Then Win32.RemoveMenu Shared1, k, 1024: Exit For
        Next
    Next
End Function

Public Function BfMenu(ByVal This As LongLong, ByVal Shared1 As LongLong, ByVal Holds As LongLong, ByVal Window As LongLong) As Long
    Dim c As OLE, b As MenuBar, h As LongLong
    Set b = BarFor(This)
    If b Is Nothing Then Exit Function
    Set c = Mine(This)
    h = FrameOf(c)
    If h = 0 Then Exit Function
    If Shared1 <> 0 Then
        Win32.SetMenu h, Shared1
        GuestBar = Shared1: GuestWindow = Window: GuestOwn = ObjPtr(b): IsGuest = False
        MenuProc = AddressOf GuestMenu
        MenuFrame = h
        Win32.DrawMenuBar h
    Else
        OwnMenus h, b
    End If
End Function

Private Sub OwnMenus(ByVal Frame As LongLong, ByVal B As MenuBar)
    If MenuFrame <> Frame Then Exit Sub
    MenuFrame = 0
    GuestBar = 0: GuestWindow = 0: GuestOwn = 0
    B.ShowBar
    Win32.DrawMenuBar Frame
End Sub

' A message to the form MenuFrame: what is about the object's menus goes to the object's window. 1: that was it. (OleSetMenuDescriptor should
' do this, but gives the commands to the form.)
Public Function GuestMenu(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim h As LongLong, b As MenuBar
    Select Case Msg
    Case 273                                                                ' WM_COMMAND
        If Not IsGuest Or L <> 0 Or W > 65535 Then Exit Function
    Case 279                                                                ' WM_INITMENUPOPUP
        If (L And &H10000) <> 0 Then IsGuest = False: Exit Function         ' (the window's own menu)
        h = W
    Case 287                                                                ' WM_MENUSELECT (all: the menus are left)
        If L <> 0 Then If (W And &H20000000) <> 0 Then Exit Function
        h = L
        If h = GuestBar Then h = Win32.GetSubMenu(h, W And 65535)
    Case 288                                                                ' WM_MENUCHAR
        If L = GuestBar Then Exit Function
        h = L
    Case 43, 44                                                             ' WM_DRAWITEM, WM_MEASUREITEM: ODT_MENU
        If W <> 0 Or MemLong(L) <> 1 Then Exit Function
    Case Else
        Exit Function
    End Select
    If h <> 0 Then
        Set b = ObjectAt(GuestOwn)
        If b.Has(h) Then
            If Msg = 279 Then IsGuest = False
            Exit Function
        End If
        If Msg = 279 Then IsGuest = True
    End If
    If h = 0 And Not IsGuest Then Exit Function
    MenuResult = Win32.SendMessageW(GuestWindow, Msg, W, L)
    GuestMenu = 1
End Function
