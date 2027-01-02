Attribute VB_Name = "Givers"
' Data sources and data consumers that other programs and libraries use (compiler/DESIGN.md "Data binding"): the interface DataSource of
' Microsoft's MSDATSRC.TLB for a class or a UserControl with DataSourceBehavior 1, and the connection point of IPropertyNotifySink for a class with
' DataBindingBehavior 1 or 2. SysCom.ComQuery asks GiverAsk, from the first such object on.
Option Explicit

Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_POINTER As Long = &H80004003
Private Const E_INVALIDARG As Long = &H80070057
Private Const DISP_E_EXCEPTION As Long = &H80020009
Private Const CONNECT_E_NOCONNECTION As Long = &H80040200
Private Const TAIL As LongLong = &H46000000000000C0^
Private Const SOURCE_LO As LongLong = &H11D0CD847C0FFAB3^
Private Const LISTENER_LO As LongLong = &H11D0CD847C0FFAB2^
Private Const SOURCE_HI As LongLong = &HED1011C9A0009A94^
Private Const PLACES_LO As LongLong = &H101ABAB4B196B284^     ' IConnectionPointContainer
Private Const PLACES_HI As LongLong = &H071D3400AA009CB6^

Private GiverTable(0 To 7) As LongLong
Private EarTable(0 To 5) As LongLong

Public Sub GiversReady()
    If DataFace <> 0 Then Exit Sub
    GiverTable(0) = AddressOf SideQuery: GiverTable(1) = AddressOf EnumAddRef: GiverTable(2) = AddressOf EnumRelease
    GiverTable(3) = AddressOf GiMember: GiverTable(4) = AddressOf GiName: GiverTable(5) = AddressOf GiCount
    GiverTable(6) = AddressOf GiListen: GiverTable(7) = AddressOf GiDeaf
    DataFace = AddressOf GiverAsk
End Sub

Private Function ObjectAt(ByVal At As LongLong) As Object
    ObjAddRef At
    MemLongLong(VarPtr(ObjectAt)) = At
End Function

' As Carriers.CarryAsk: Info -3: whether the object at At tells of changes to its properties (0); -1: Iid, an IPropertyNotifySink, wants to be
' told, Out gets its number; -2: the one with the number Iid does not any more. Else Out gets the interface Iid.
Public Function GiverAsk(ByVal At As LongLong, ByVal Info As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim o As Object, b As BoundClass, s As SourcePart
    GiverAsk = E_NOINTERFACE
    If Info < -3 Or Info >= 0 Then
        If MemLongLong(Iid) = SOURCE_LO And MemLongLong(Iid + 8) = SOURCE_HI Then
            Set s = PartAt(At, o)
            If Not s Is Nothing Then MemLongLong(Out) = SideNew(VarPtr(GiverTable(0)), At, Info): GiverAsk = 0
            Exit Function
        End If
        If MemLongLong(Iid) <> PLACES_LO Or MemLongLong(Iid + 8) <> PLACES_HI Then Exit Function
    End If
    Set o = ObjectAt(At)
    If Not TypeOf o Is BoundClass Then Exit Function
    Set b = o
    If Not b.TellsChanges Then Exit Function
    GiverAsk = 0
    Select Case Info
    Case -3
    Case -2: If Not b.Watchers.Drop(CLng(Iid), 0) Then GiverAsk = CONNECT_E_NOCONNECTION
    Case -1: MemLong(Out) = b.Watchers.Add(Iid)
    Case Else: MemLongLong(Out) = ConnectionsOf(At, Info)
    End Select
End Function

' What makes the object at At a data source, Nothing: it is none. Of: the one that gives, for a control on a form what is inside.
Private Function PartAt(ByVal At As LongLong, ByRef Of As Object) As SourcePart
    Dim o As Object, b As BoundClass, u As UserControl, e As VBControlExtender
    Set o = ObjectAt(At)
    If TypeOf o Is VBControlExtender Then
        Set e = o
        Set o = e.Object
        If o Is Nothing Then Exit Function
        If ObjForeign(ObjPtr(o)) Then Exit Function
    End If
    If TypeOf o Is BoundClass Then
        Set b = o
        If b.GivesData Then Set PartAt = b.Part
    ElseIf TypeOf o Is UserControl Then
        Set u = o
        If u.GivesData Then Set PartAt = u.Gives
    End If
    Set Of = o
End Function

' ---------------------------------------------------------------- DataSource

Private Function Mine(ByVal This As LongLong) As SourcePart
    Dim o As Object
    Set Mine = PartAt(MemLongLong(This + 16), o)
End Function

Public Function GiMember(ByVal This As LongLong, ByVal Name As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim o As Object, g As Object, s As SourcePart
    If Iid = 0 Or Out = 0 Then GiMember = E_POINTER: Exit Function
    MemLongLong(Out) = 0
    On Error GoTo Failed
    Set s = PartAt(MemLongLong(This + 16), o)
    If Not s.GivenFor(o, ComText(Name), g) Then GiMember = DISP_E_EXCEPTION: Exit Function
    If Not g Is Nothing Then GiMember = HandGiven(g, Iid, Out)
    Exit Function
Failed:
    GiMember = ComTell(0, 0)
End Function

' The interface Iid of the records G: of the Recordset itself, or of what is inside it (IRowset and its kin).
Private Function HandGiven(ByVal G As Object, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim p As LongLong, q As LongLong, id As Guid, slot As Long
    If Feeds.IsRecordset(G) Then If G.State = 0 Then HandGiven = &H800A0E78: Exit Function
    HandGiven = ComCall(ObjPtr(G), 0, Iid, Out)
    If Not ObjForeign(ObjPtr(G)) Then StrayObjects = 1: Exit Function
    If HandGiven >= 0 Then Exit Function
    id.Lo = &H0010000000000283^: id.Hi = &HA42E6D00AA000080^                              ' ADORecordsetConstruction
    p = SysComQuery(ObjPtr(G), VarPtr(id))
    If p = 0 Then Exit Function
    For slot = 7 To 11 Step 4                                                             ' its Rowset, its RowPosition
        q = 0
        If ComCall(p, slot, VarPtr(q)) >= 0 And q <> 0 Then
            HandGiven = ComCall(q, 0, Iid, Out)
            ObjRelease q
            If HandGiven >= 0 Then Exit For
        End If
    Next
    ObjRelease p
End Function

Public Function GiName(ByVal This As LongLong, ByVal Index As Long, ByVal Out As LongLong) As Long
    Dim m As DataMembers, s As String
    If Out = 0 Then GiName = E_POINTER: Exit Function
    MemLongLong(Out) = 0
    Set m = Mine(This).Members
    If Index < 0 Or Index >= m.Count Then GiName = E_INVALIDARG: Exit Function
    s = m.Item(Index + 1)
    MemLongLong(Out) = NewText(StrPtr(s))
End Function

Public Function GiCount(ByVal This As LongLong, ByVal Out As LongLong) As Long
    If Out = 0 Then GiCount = E_POINTER: Exit Function
    MemLong(Out) = Mine(This).Members.Count
End Function

Public Function GiListen(ByVal This As LongLong, ByVal Listener As LongLong) As Long
    Dim n As Long
    If Listener = 0 Then GiListen = E_POINTER: Exit Function
    n = Mine(This).Hearers.Add(Listener)
End Function

Public Function GiDeaf(ByVal This As LongLong, ByVal Listener As LongLong) As Long
    Dim b As Boolean
    b = Mine(This).Hearers.Drop(0, Listener)
End Function

' ---------------------------------------------------------------- the other side: a source of another program or library

' Its DataSource interface, counted, 0: it has none.
Public Function SourceFace(ByVal P As LongLong) As LongLong
    Dim g As Guid
    g.Lo = SOURCE_LO: g.Hi = SOURCE_HI
    SourceFace = SysComQuery(P, VarPtr(g))
End Function

' What it gives by the name Member. False: it does not give an object, but something that only ADO knows how to use.
Public Function FarGiven(ByVal Face As LongLong, ByVal Member As String, ByRef Records As Object) As Boolean
    Dim g As Guid, b As LongLong, p As LongLong, own As LongLong
    g.Lo = &H20400: g.Hi = TAIL
    b = NewText(StrPtr(Member))
    FarGiven = (ComCall(Face, 3, b, VarPtr(g), VarPtr(p)) >= 0)
    SysFreeString b
    If p = 0 Then Exit Function
    If ObjForeign(p) Then own = SysComInner(p)
    If own <> 0 Then ObjAddRef own: ObjRelease p: p = own
    MemLongLong(VarPtr(Records)) = p
End Function

' The DataSourceListener of the DataBinding at Binding. +0 its table, +8 its count, +16 the DataBinding, 0: it is over, +24 its thread, +32 the number
' of that home, +40 (Long) 1: it was told something on another thread.
Public Function EarNew(ByVal Binding As LongLong) As LongLong
    EarTable(0) = AddressOf EarQuery: EarTable(1) = AddressOf EnumAddRef: EarTable(2) = AddressOf FeRelease
    EarTable(3) = AddressOf EarChanged: EarTable(4) = AddressOf EarNone: EarTable(5) = AddressOf EarNone
    EarNew = MemAlloc(48)
    MemLongLong(EarNew) = VarPtr(EarTable(0))
    MemLongLong(EarNew + 8) = 1
    MemLongLong(EarNew + 16) = Binding
    MemLongLong(EarNew + 24) = SysThreadId()
    MemLongLong(EarNew + 40) = 0
    If ProjectCarried Then MemLongLong(EarNew + 32) = HomeNumber
End Function

Public Function EarQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    EarQuery = E_NOINTERFACE
    If Not (MemLongLong(Iid) = 0 And MemLongLong(Iid + 8) = TAIL) Then
        If MemLongLong(Iid) <> LISTENER_LO Or MemLongLong(Iid + 8) <> SOURCE_HI Then Exit Function
    End If
    MemLongLong(Out) = This
    EarQuery = EnumAddRef(This) And 0
End Function

Public Function EarChanged(ByVal This As LongLong, ByVal Name As LongLong) As Long
    Dim b As DataBinding, k As Long
    If MemLongLong(This + 16) = 0 Then Exit Function
    If ProjectCarried Then
        If MemLongLong(This + 24) <> SysThreadId() Then
            k = AtomicExchange(MemLong(This + 40), 1)
            CarryLook MemLongLong(This + 32)
            Exit Function
        End If
    End If
    Set b = ObjectAt(MemLongLong(This + 16))
    On Error GoTo Failed
    b.GivenAgain ComText(Name)
    Exit Function
Failed:
    EventEnd 1
End Function

Public Function EarNone(ByVal This As LongLong, ByVal Name As LongLong) As Long
End Function
