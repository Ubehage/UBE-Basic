Attribute VB_Name = "OleDrag"
' OLE drag and drop (vb6-lang/20-forms.md "OLE drag and drop"): between the program's own forms and controls and with other programs.
' What the events are and what a control does by itself is in OleCarry.bas. Here Windows drags; it asks the small COM objects below, whose
' vtables are the functions at the end. The first member of a program that has to do with it sets FormData.OleProc to OleMessage.
Option Explicit

Private Declare Function OleInitialize Lib "ole32" (ByVal pvReserved As LongPtr) As Long
Private Declare Function RegisterDragDrop Lib "ole32" (ByVal hWnd As LongPtr, ByVal pDropTarget As LongPtr) As Long
Private Declare Function RevokeDragDrop Lib "ole32" (ByVal hWnd As LongPtr) As Long
Private Declare Function DoDragDrop Lib "ole32" (ByVal pDataObj As LongPtr, ByVal pDropSource As LongPtr, ByVal dwOKEffects As Long, ByVal pdwEffect As LongPtr) As Long
Private Declare Sub ReleaseStgMedium Lib "ole32" (ByVal pMedium As LongPtr)
Private Declare Function SHCreateStdEnumFmtEtc Lib "shell32" (ByVal cfmt As Long, ByVal afmt As LongPtr, ByVal ppEnum As LongPtr) As Long

Private Const IID_END As LongLong = &H46000000000000C0^     ' the second half of the ids of COM's own interfaces
Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_NOTIMPL As Long = &H80004001
Private Const NO_FORMAT As Long = &H80040064                ' DV_E_FORMATETC
Private Const NO_ADVICE As Long = &H80040003                ' OLE_E_ADVISENOTSUPPORTED

Private PerFormThread mReady As Boolean
Private mDataTable(0 To 11) As LongLong
Private mSourceTable(0 To 4) As LongLong
Private mTargetTable(0 To 6) As LongLong
Private mSourceFace As LongLong           ' the two objects that there is one of: each is only its vtable's address
Private mTargetFace As LongLong

' ---------------------------------------------------------------- the start

Private Sub Start()
    If mReady Then Exit Sub
    mReady = True
    SysComStart
    If ProjectCarried Then OleApart
    OleInitialize 0
    If ProjectCarried Then PartHere
    mDataTable(0) = AddressOf DataQuery: mDataTable(1) = AddressOf DataAddRef: mDataTable(2) = AddressOf DataRelease
    mDataTable(3) = AddressOf DataGet: mDataTable(4) = AddressOf DataGetHere: mDataTable(5) = AddressOf DataAsk
    mDataTable(6) = AddressOf DataSame: mDataTable(7) = AddressOf DataSet: mDataTable(8) = AddressOf DataList
    mDataTable(9) = AddressOf DataAdvise: mDataTable(10) = AddressOf DataUnadvise: mDataTable(11) = AddressOf DataAdvices
    mSourceTable(0) = AddressOf SourceQuery: mSourceTable(1) = AddressOf FaceCount: mSourceTable(2) = AddressOf FaceCount
    mSourceTable(3) = AddressOf SourceGoesOn: mSourceTable(4) = AddressOf SourceFeed
    mTargetTable(0) = AddressOf TargetQuery: mTargetTable(1) = AddressOf FaceCount: mTargetTable(2) = AddressOf FaceCount
    mTargetTable(3) = AddressOf TargetEnter: mTargetTable(4) = AddressOf TargetOver: mTargetTable(5) = AddressOf TargetLeave
    mTargetTable(6) = AddressOf TargetDrop
    mSourceFace = VarPtr(mSourceTable(0))
    mTargetFace = VarPtr(mTargetTable(0))
End Sub

' FormData.WindowProc and the forms call it. Msg 1: the window of a form is there, and things may be dropped on it from now on; 2: it goes;
' 513: the left button goes down. Not 0: the press began to drag something.
Public Function OleMessage(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Start
    Select Case Msg
    Case 1
        RegisterDragDrop hWnd, VarPtr(mTargetFace)
    Case 2
        RevokeDragDrop hWnd
    Case 513
        OleMessage = DragPressed(hWnd, W, L)
    End Select
End Function

' OLEDrag.
Public Sub Drag(ByVal From As Visual)
    Start
    DragCarry From, Empty, 0
End Sub

' D's data goes with the mouse, until it is dropped or the drag is given up; gives what was done with it.
Public Function CarryData(ByVal D As DataObject, ByVal Allowed As Long) As Long
    Dim data As LongLong
    data = NewData(D)
#If GtkControls Then
    Dim joined As Boolean
    If GtkCarrying Then joined = GtkSys.JoinInput(True)
#End If
    If DoDragDrop(data, VarPtr(mSourceFace), Allowed, VarPtr(CarryData)) <> &H40100 Then CarryData = 0       ' DRAGDROP_S_DROP
#If GtkControls Then
    If joined Then joined = GtkSys.JoinInput(False)
#End If
    DataRelease data
End Function

' The source has promised something that is wanted now.
Public Sub AskSource(ByVal Code As Long)
    DragAsks Code
End Sub

' ---------------------------------------------------------------- reading what another program has (an IDataObject)

' FORMATETC: the format, all of it (DVASPECT_CONTENT, index -1), in the kind of thing that VB reads it from.
Private Sub Describe(F() As LongLong, ByVal Code As Long)
    F(0) = Code: F(1) = 0
    F(2) = &HFFFFFFFF00000001^
    F(3) = HolderOf(Code)
End Sub

Public Function Offers(ByVal Data As LongLong, ByVal Code As Long) As Boolean
    Dim f(0 To 3) As LongLong
    Describe f, Code
    Offers = (ComCall(Data, 5, VarPtr(f(0))) = 0)
    If Not Offers And (Code = 2 Or Code = 8) Then Offers = Offers(Data, PngCode())
End Function

' Gets it, as a STGMEDIUM: the kind of thing, its handle. Error 461 when that fails.
Private Sub Obtain(ByVal Data As LongLong, ByVal Code As Long, M() As LongLong)
    If Not Obtained(Data, Code, M) Then FormError 461
End Sub

Private Function Obtained(ByVal Data As LongLong, ByVal Code As Long, M() As LongLong) As Boolean
    Dim f(0 To 3) As LongLong
    Describe f, Code
    If ComCall(Data, 3, VarPtr(f(0)), VarPtr(M(0))) <> 0 Then Exit Function
    Obtained = (M(0) And 255) = f(3) And M(1) <> 0
    If Not Obtained Then ReleaseStgMedium VarPtr(M(0))
End Function

Public Function Fetch(ByVal Data As LongLong, ByVal Code As Long) As Variant
    Dim m(0 To 2) As LongLong, n As Long, s As String
    If Code = 2 Or Code = 8 Then
        ' with its opacity, when that is there
        If Obtained(Data, PngCode(), m) Then
            On Error Resume Next
            Set Fetch = ValueOf(m(1), PngCode())
            n = Err.Number
            On Error GoTo 0
            ReleaseStgMedium VarPtr(m(0))
            If n = 0 Then Exit Function
            ErrClear
        End If
    End If
    Obtain Data, Code, m
    On Error Resume Next
    If IsPictureFormat(Code) Then Set Fetch = ValueOf(m(1), Code) Else Fetch = ValueOf(m(1), Code)
    n = Err.Number: s = Err.Description
    On Error GoTo 0
    ReleaseStgMedium VarPtr(m(0))
    If n <> 0 Then Err.Raise n, , s
End Function

Public Function FetchText(ByVal Data As LongLong) As String
    Dim m(0 To 2) As LongLong
    Obtain Data, 13, m
    FetchText = TextOf(m(1))
    ReleaseStgMedium VarPtr(m(0))
End Function

Public Function FetchFiles(ByVal Data As LongLong, Names() As String) As Long
    Dim m(0 To 2) As LongLong
    Obtain Data, 15, m
    FetchFiles = FilesOf(m(1), Names)
    ReleaseStgMedium VarPtr(m(0))
End Function

' ---------------------------------------------------------------- COM's side: IDataObject
' +0 its vtable, +8 its count, +16 the DataObject, which it holds.

Private Function NewData(ByVal D As DataObject) As LongLong
    NewData = MemAlloc(24)
    MemLongLong(NewData) = VarPtr(mDataTable(0))
    MemLongLong(NewData + 8) = 1
    MemLongLong(NewData + 16) = ObjPtr(D)
    ObjAddRef ObjPtr(D)
End Function

Private Function DataAt(ByVal This As LongLong) As DataObject
    Dim d As DataObject
    MemLongLong(VarPtr(d)) = MemLongLong(This + 16)       ' borrowed
    Set DataAt = d
    MemLongLong(VarPtr(d)) = 0
End Function

Private Function Queried(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong, ByVal Own As LongLong) As Long
    MemLongLong(Out) = 0
    Queried = E_NOINTERFACE
    If MemLongLong(Iid + 8) <> IID_END Then Exit Function
    If MemLongLong(Iid) <> 0 And MemLongLong(Iid) <> Own Then Exit Function
    MemLongLong(Out) = This
    Queried = 0
End Function

Public Function DataQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    DataQuery = Queried(This, Iid, Out, &H10E)
    If DataQuery = 0 Then DataAddRef This
End Function

Public Function DataAddRef(ByVal This As LongLong) As Long
    DataAddRef = AtomicAdd(MemLongLong(This + 8), 1)
End Function

Public Function DataRelease(ByVal This As LongLong) As Long
    DataRelease = AtomicAdd(MemLongLong(This + 8), -1)
    If DataRelease > 0 Then Exit Function
    ObjRelease MemLongLong(This + 16)
    MemFree This
End Function

' The format of the picture that is there to give as PNG as well; 0 for none. (A program may have given bytes in that format itself.)
Private Function PngFrom(ByVal D As DataObject) As Long
    If Not D.Has(PngCode()) Then PngFrom = D.Origin(8)
End Function

' Whether there is something for a FORMATETC.
Private Function Known(ByVal D As DataObject, ByVal F As LongLong) As Boolean
    Dim code As Long
    code = MemInteger(F) And 65535
    If (MemLong(F + 16) And 1) = 0 Then Exit Function
    If (MemLong(F + 24) And HolderOf(code)) = 0 Then Exit Function
    Known = D.Has(code)
    If Not Known And code = PngCode() Then Known = D.IsClear(PngFrom(D))
End Function

Public Function DataGet(ByVal This As LongLong, ByVal F As LongLong, ByVal M As LongLong) As Long
    Dim d As DataObject, code As Long, from As Long, h As LongLong, n() As String, k As Long
    On Error GoTo Failed
    MemZero M, 24
    Set d = DataAt(This)
    DataGet = NO_FORMAT
    code = MemInteger(F) And 65535
    from = d.Origin(code)
    If code = PngCode() And from = 0 And (MemLong(F + 24) And 1) <> 0 Then
        from = PngFrom(d)
        If from = 0 Then Exit Function
    ElseIf Not Known(d, F) Then
        Exit Function
    End If
    If code = 15 Then
        k = d.SuppliedFiles(n)
        If k > 0 Then h = FilesHandle(n, k)
    Else
        h = HandleOf(d.Supplied(from), code)
        If h = 0 And code = PngCode() Then If d.IsClear(from) Then h = SolidPng(d.Supplied(from))         ' (it was listed)
    End If
    If h = 0 Then Exit Function
    MemLong(M) = HolderOf(code)
    MemLongLong(M + 8) = h
    DataGet = 0
    Exit Function
Failed:
    ErrClear
End Function

Public Function DataGetHere(ByVal This As LongLong, ByVal F As LongLong, ByVal M As LongLong) As Long
    DataGetHere = NO_FORMAT
End Function

Public Function DataAsk(ByVal This As LongLong, ByVal F As LongLong) As Long
    If Not Known(DataAt(This), F) Then DataAsk = NO_FORMAT
End Function

Public Function DataSame(ByVal This As LongLong, ByVal F As LongLong, ByVal Out As LongLong) As Long
    MemCopy Out, F, 32
    MemLongLong(Out + 8) = 0
    DataSame = &H40130                                    ' DATA_S_SAMEFORMATETC
End Function

Public Function DataSet(ByVal This As LongLong, ByVal F As LongLong, ByVal M As LongLong, ByVal Takes As Long) As Long
    DataSet = E_NOTIMPL
End Function

Public Function DataList(ByVal This As LongLong, ByVal Direction As Long, ByVal Out As LongLong) As Long
    Dim d As DataObject, f() As LongLong, one(0 To 3) As LongLong, i As Long, k As Long, code As Long
    MemLongLong(Out) = 0
    DataList = E_NOTIMPL
    If Direction <> 1 Then Exit Function                  ' DATADIR_GET
    Set d = DataAt(This)
    ReDim f(0 To d.FormatCount * 8 + 7)
    For i = 0 To d.FormatCount - 1
        code = d.FormatAt(i)
        If code = PngFrom(d) Then If d.IsClear(code) Then AddFormat f, k, PngCode()       ' (first, as on the clipboard)
        AddFormat f, k, code
        If code = 1 Then If d.Origin(13) = 1 Then AddFormat f, k, 13
        If code = 2 Then If d.Origin(8) = 2 Then AddFormat f, k, 8
        If code = 8 Then If d.Origin(2) = 8 Then AddFormat f, k, 2
    Next
    DataList = SHCreateStdEnumFmtEtc(k, VarPtr(f(0)), Out)
End Function

Private Sub AddFormat(F() As LongLong, ByRef Count As Long, ByVal Code As Long)
    Dim one(0 To 3) As LongLong
    Describe one, Code
    MemCopy VarPtr(F(Count * 4)), VarPtr(one(0)), 32
    Count = Count + 1
End Sub

Public Function DataAdvise(ByVal This As LongLong, ByVal F As LongLong, ByVal How As Long, ByVal Sink As LongLong, ByVal Out As LongLong) As Long
    DataAdvise = NO_ADVICE
End Function

Public Function DataUnadvise(ByVal This As LongLong, ByVal Which As Long) As Long
    DataUnadvise = NO_ADVICE
End Function

Public Function DataAdvices(ByVal This As LongLong, ByVal Out As LongLong) As Long
    DataAdvices = NO_ADVICE
End Function

' ---------------------------------------------------------------- IDropSource and IDropTarget: one of each, that is always there

Public Function FaceCount(ByVal This As LongLong) As Long
    FaceCount = 2
End Function

Public Function SourceQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    SourceQuery = Queried(This, Iid, Out, &H121)
End Function

Public Function SourceGoesOn(ByVal This As LongLong, ByVal Escape As Long, ByVal Keys As Long) As Long
#If GtkControls Then
    If GtkCarrying And GtkEscaped Then Escape = 1
#End If
    SourceGoesOn = Choose(DragGoesOn(Escape <> 0, Keys) + 1, 0, &H40101, &H40100)      ' DRAGDROP_S_CANCEL, DRAGDROP_S_DROP
End Function

Public Function SourceFeed(ByVal This As LongLong, ByVal Effect As Long) As Long
    If Not DragShowsOwn(Effect) Then SourceFeed = &H40102     ' DRAGDROP_S_USEDEFAULTCURSORS
#If GtkControls Then
    GtkDoAll
#End If
End Function

Public Function TargetQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    TargetQuery = Queried(This, Iid, Out, &H122)
End Function

Public Function TargetEnter(ByVal This As LongLong, ByVal Data As LongLong, ByVal Keys As Long, ByVal Place As LongLong, ByVal Effect As LongLong) As Long
    DragEnters Data
    DragHovers Place, Keys, Effect, False
End Function

Public Function TargetOver(ByVal This As LongLong, ByVal Keys As Long, ByVal Place As LongLong, ByVal Effect As LongLong) As Long
    DragHovers Place, Keys, Effect, False
End Function

Public Function TargetLeave(ByVal This As LongLong) As Long
    DragLeaves
End Function

Public Function TargetDrop(ByVal This As LongLong, ByVal Data As LongLong, ByVal Keys As Long, ByVal Place As LongLong, ByVal Effect As LongLong) As Long
    DragDrops Data, Place, Keys, Effect
End Function
