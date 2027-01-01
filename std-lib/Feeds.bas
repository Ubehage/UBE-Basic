Attribute VB_Name = "Feeds"
' Data binding (compiler/DESIGN.md "Data binding"): what turns an object into a Feed, and what controls and forms tell. A program without it has none
' of this: FormData.BindProc and DataProc are set by the first DataBinding and the first Data control.
Option Explicit

Private Const TAIL As LongLong = &H46000000000000C0^
Private Const CP_TAIL As LongLong = &H071D3400AA009CB6^
Private Const E_NOINTERFACE As Long = &H80004002

Private PerFormThread mKept() As LongLong       ' the Feeds of ADO Recordsets, by address: controls that show the same one share it
Private PerFormThread mKeptCount As Long
Private PerFormThread mMarks() As Variant       ' where each stood when it was shown last (its Bookmark): only in a program with threads
Public PerFormThread MovedAway As Boolean       ' Feed.LeavingLate
Private PerFormThread mMarkRoom As Long
Private mSinkTable(0 To 6) As LongLong

' ---------------------------------------------------------------- what controls and forms tell

' FormData.BindProc. What 0: the control at At has another value, 1: it was clicked, 2: it is to be bound as the one at Other is,
' 3: its property with the name at Other (a String) has changed, 4: it is to show none any more.
Public Function BindTell(ByVal At As LongLong, ByVal What As Long, ByVal Other As LongLong) As Long
    Dim v As Visual, c As Control
    Set v = VisualAt(At)
    Select Case What
    Case 0: If Not v.Bound Is Nothing Then v.Bound.Altered
    Case 1: If Not v.Bound Is Nothing Then If v.ClickAlters Then v.Bound.Altered
    Case 2: v.BindAs VisualAt(Other)
    Case 3: v.PropertyAltered StrTake(StrCopy(Other))
    Case 4: v.Unbind
    End Select
End Function

' The controls of a form are made: they find their sources by name.
Public Sub JoinAll(ByVal On1 As Form)
    Dim c As Control
    For Each c In On1.Items
        c.JoinSource On1
    Next
End Sub

' The control on a form that a .frm names: Data1 or Data1(2).
Public Function SourceOn(ByVal On1 As Form, ByVal Name As String) As Control
    Dim p As Long, a As ControlArray
    p = InStr(Name, "(")
    If p = 0 Then Set SourceOn = On1.ControlNamed(Name): Exit Function
    Set a = On1.ArrayNamed(Trim$(Left$(Name, p - 1)))
    If Not a Is Nothing Then Set SourceOn = a.Item(Val(Mid$(Name, p + 1)))
End Function

' FormData.DataProc. What 1: the form at At has had Load, its Data controls open; 2: it is about to be unloaded: 1 when one of them says no;
' 3: a message is done.
Public Function DataTell(ByVal At As LongLong, ByVal What As Long, ByVal Other As LongLong) As Long
    Dim c As Control, all() As LongLong, n As Long, i As Long, f As Form
    If What = 3 Then DataSets.LookAll: Exit Function
    Set f = FormObject(At)
    ReDim all(0 To f.Items.Count)
    For Each c In f.Items
        If TypeOf c Is Data Then all(n) = ObjPtr(c): n = n + 1
    Next
    For i = 0 To n - 1
        If Not f.IsLoaded Then Exit Function
        If What = 1 Then DataAt(all(i)).OpenFirst Else If Not DataAt(all(i)).AskLeave() Then DataTell = 1: Exit Function
    Next
End Function

Public Function DataAt(ByVal At As LongLong) As Data
    Set DataAt = VisualAt(At)
End Function

' ---------------------------------------------------------------- UserControls and ActiveX controls

Public Sub PutInside(ByVal At As LongLong, ByVal Name As String, ByVal Value As Variant)
    Dim e As VBControlExtender
    Set e = VisualAt(At)
    PutInto e.Object, Name, Value
End Sub

Public Sub PutInto(ByVal Of As Object, ByVal Name As String, ByVal Value As Variant)
    If IsEmpty(Value) Or IsNull(Value) Then Value = NoneFor(Of, Name)
    CallByName Of, Name, vbLet, Value
End Sub

Public Function InsideValue(ByVal At As LongLong, ByVal Name As String) As Variant
    Dim e As VBControlExtender
    Set e = VisualAt(At)
    InsideValue = CallByName(e.Object, Name, vbGet)
End Function

' No value: "" for a text, else 0.
Private Function NoneFor(ByVal Of As Object, ByVal Name As String) As Variant
    Dim v As Variant
    On Error Resume Next
    v = CallByName(Of, Name, vbGet)
    Select Case VarType(v)
    Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDate, vbDecimal, vbByte, vbLongLong: NoneFor = 0
    Case vbBoolean: NoneFor = False
    Case Else: NoneFor = ""
    End Select
End Function

' ---------------------------------------------------------------- sources

Public Function NoField(ByVal Name As String) As Boolean
    Err.Raise 545, , "Unable to bind to field or DataMember: '" & Name & "'"
End Function

' The records that an object gives, Nothing: it is no source.
Public Function FeedOf(ByVal Source As Object, ByVal Member As String) As Feed
    Dim o As Object, p As LongLong
    Set o = Source
    If ObjForeign(ObjPtr(o)) Then Set FeedOf = FarFeed(o, Member): Exit Function
    If TypeOf o Is BoundClass Then Set FeedOf = PartOf(o).FeedFor(o, Member): Exit Function
    If TypeOf o Is VBControlExtender Then Set FeedOf = InsideFeed(o, Member)
End Function

Private Function PartOf(ByVal Of As BoundClass) As SourcePart
    Set PartOf = Of.Part
End Function

Private Function InsideFeed(ByVal Of As VBControlExtender, ByVal Member As String) As Feed
    Dim u As UserControl
    If Not TypeOf Of.Object Is UserControl Then Set InsideFeed = FarFeed(Of.Object, Member): Exit Function
    Set u = Of.Object
    If u.GivesData Then Set InsideFeed = u.Gives.FeedFor(u, Member)
End Function

Private Function Asked(ByVal P As LongLong, ByVal Lo As LongLong, ByVal Hi As LongLong) As LongLong
    Dim g As Guid
    g.Lo = Lo: g.Hi = Hi
    Asked = SysComQuery(P, VarPtr(g))
End Function

' An object of another program or library: an ADO Recordset, or what ADO can make one of.
Private Function FarFeed(ByVal Source As Object, ByVal Member As String) As Feed
    Dim key As LongLong, i As Long, p As LongLong, rs As Object, given As Boolean
    p = Asked(ObjPtr(Source), 0, TAIL)
    If p = 0 Then Exit Function
    key = p
    ObjRelease p
    For i = 0 To mKeptCount - 1
        If FeedAt(mKept(i)).Key = key Then Set FarFeed = FeedAt(mKept(i)): Exit Function
    Next
    p = SinkPoint(ObjPtr(Source))
    If p <> 0 Then
        ObjRelease p
        Set FarFeed = New Feed
        Keep ObjPtr(FarFeed)
        FarFeed.Follow Source, key
        Exit Function
    End If
    p = Givers.SourceFace(ObjPtr(Source))
    If p = 0 Then Exit Function
    given = Givers.FarGiven(p, Member, rs)
    ObjRelease p
    If given Then Set FarFeed = GivenFeed(rs): Exit Function
    On Error GoTo None
    Set rs = CreateObject("ADODB.Recordset")
    rs.DataMember = Member
    Set rs.DataSource = Source
    Set FarFeed = FarFeed(rs, "")
None:
End Function

' It is an ADO Recordset.
Public Function IsRecordset(ByVal Of As Object) As Boolean
    Dim p As LongLong
    If Not ObjForeign(ObjPtr(Of)) Then Exit Function
    p = SinkPoint(ObjPtr(Of))
    If p <> 0 Then ObjRelease p: IsRecordset = True
End Function

' It can be read as a Recordset: it says whether it stands on a record. (Its Fields may want a name.)
Public Function IsRecords(ByVal Of As Object) As Boolean
    Dim over As Boolean
    On Error GoTo None
    over = Of.EOF
    IsRecords = True
None:
End Function

' What tells the DataBinding at Binding of changes in Source, Nothing: it is none of another program or library.
Public Function HearOf(ByVal Source As Object, ByVal Binding As LongLong) As FarSource
    Dim o As Object, e As VBControlExtender, f As FarSource
    If Source Is Nothing Then Exit Function
    Set o = Source
    If Not ObjForeign(ObjPtr(o)) Then
        If Not TypeOf o Is VBControlExtender Then Exit Function
        Set e = o
        Set o = e.Object
        If o Is Nothing Then Exit Function
        If Not ObjForeign(ObjPtr(o)) Then Exit Function
    End If
    Set f = New FarSource
    If f.Hear(o, Binding) Then Set HearOf = f
End Function

' What a data source gave: an ADO Recordset, or an object that has Fields, BOF and EOF as a Recordset does.
Public Function GivenFeed(ByVal Records As Object) As Feed
    If Records Is Nothing Then Exit Function
    If IsRecordset(Records) Then Set GivenFeed = FarFeed(Records, ""): Exit Function
    If Not IsRecords(Records) Then Exit Function
    Set GivenFeed = New Feed
    Set GivenFeed.Records = Records
    GivenFeed.IsDirect = True
End Function

Private Function FeedAt(ByVal At As LongLong) As Feed
    ObjAddRef At
    MemLongLong(VarPtr(FeedAt)) = At
End Function

Private Sub Keep(ByVal At As LongLong)
    If mKeptCount = 0 Then ReDim mKept(0 To 7) Else If mKeptCount > UBound(mKept) Then ReDim Preserve mKept(0 To 2 * mKeptCount)
    If ProjectCarried Then BeforeCall = AddressOf CatchUpAll
    mKept(mKeptCount) = At
    mKeptCount = mKeptCount + 1
End Sub

Public Sub Forget(ByVal At As LongLong)
    Dim i As Long, k As Long
    For i = 0 To mKeptCount - 1
        If ProjectCarried Then
            If mKept(i) <> At And k < i Then MarkRoom: mMarks(k) = mMarks(i)
        End If
        If mKept(i) <> At Then mKept(k) = mKept(i): k = k + 1
    Next
    mKeptCount = k
End Sub

' ---- records that another thread moves. ADO tells the windows' thread of it by a message, so after the move: what a control had changed is then written where the
' records stood before.

Private Sub MarkRoom()
    If mKeptCount <= mMarkRoom Then Exit Sub
    mMarkRoom = UBound(mKept) + 1
    ReDim Preserve mMarks(0 To mMarkRoom - 1)
End Sub

' (Carry.BeforeCall) A thread sets or reads controls: those that show records show the ones of now first.
Public Function CatchUpAll() As Long
    Dim i As Long, k As Long, f As Feed
    On Error GoTo Done
    ' (first what ADO's messages say, an update that was cancelled for example: later it would undo what the call sets)
    If ProjectCarried Then
        If CrossProc <> 0 And Not ByMessage Then k = ComCall(CrossProc, -1, CROSS_NOW, 0, VarPtr(ByMessage), 0)
    End If
    For i = mKeptCount - 1 To 0 Step -1
        If i < mKeptCount Then Set f = FeedAt(mKept(i)): f.CatchUp: Set f = Nothing
    Next
Done:
End Function

Private Function MarkIn(ByVal RS As Object) As Variant
    On Error Resume Next
    MarkIn = RS.Bookmark
    If Err.Number <> 0 Then MarkIn = Empty
End Function

' The records of the Feed at At are shown where they stand now.
Public Sub MarkNow(ByVal At As LongLong, ByVal RS As Object)
    Dim i As Long, v As Variant
    For i = 0 To mKeptCount - 1
        If mKept(i) = At Then Exit For
    Next
    If i = mKeptCount Then Exit Sub
    v = MarkIn(RS)
    MarkRoom
    mMarks(i) = v
End Sub

' They do not stand there any more.
Public Function HasLeft(ByVal At As LongLong, ByVal RS As Object) As Boolean
    Dim i As Long, v As Variant
    For i = 0 To mKeptCount - 1
        If mKept(i) = At Then Exit For
    Next
    If i = mKeptCount Then Exit Function
    MarkRoom
    v = MarkIn(RS)
    If VarType(v) = VarType(mMarks(i)) Then If IsEmpty(v) Then Exit Function Else If IsArray(v) Then Exit Function Else If v = mMarks(i) Then Exit Function
    HasLeft = True
End Function

' Others that still stand there, Nothing: these records have no such way.
Public Function StandIn(ByVal At As LongLong, ByVal RS As Object) As Object
    Dim i As Long
    For i = 0 To mKeptCount - 1
        If mKept(i) = At Then Exit For
    Next
    If i = mKeptCount Then Exit Function
    If IsEmpty(mMarks(i)) Then Exit Function
    On Error GoTo None
    Set StandIn = RS.Clone
    StandIn.Bookmark = mMarks(i)
    Exit Function
None:
    Set StandIn = Nothing
End Function

' ---------------------------------------------------------------- what an ADO Recordset tells (its RecordsetEvents)
' The object that it calls: +0 the table, +8 the count, +16 the Feed (0: over), +24 the connection point, +32 its cookie.

Private Function SinkPoint(ByVal Source As LongLong) As LongLong
    Dim p As LongLong, g As Guid
    p = Asked(Source, &H101ABAB4B196B284^, CP_TAIL)                                       ' IConnectionPointContainer
    If p = 0 Then Exit Function
    g.Lo = &H0010000000000266^: g.Hi = &HA42E6D00AA000080^                                  ' RecordsetEvents
    If ComCall(p, 4, VarPtr(g), VarPtr(SinkPoint)) < 0 Then SinkPoint = 0
    ObjRelease p
End Function

Public Function SinkNew(ByVal Feed1 As LongLong, ByVal Source As LongLong) As LongLong
    Dim p As LongLong
    p = SinkPoint(Source)
    If p = 0 Then Exit Function
    mSinkTable(0) = AddressOf FeQuery: mSinkTable(1) = AddressOf EnumAddRef: mSinkTable(2) = AddressOf FeRelease
    mSinkTable(3) = AddressOf ComInfoCount: mSinkTable(4) = AddressOf ComInfo: mSinkTable(5) = AddressOf SinkIds: mSinkTable(6) = AddressOf FeInvoke
    SinkNew = MemAlloc(40)
    MemLongLong(SinkNew) = VarPtr(mSinkTable(0))
    MemLongLong(SinkNew + 8) = 1
    MemLongLong(SinkNew + 16) = Feed1
    MemLongLong(SinkNew + 24) = p
    If ComCall(p, 5, SinkNew, SinkNew + 32) < 0 Then MemLong(SinkNew + 32) = 0
End Function

Public Sub SinkEnd(ByVal Sink As LongLong)
    Dim k As Long
    MemLongLong(Sink + 16) = 0
    If MemLong(Sink + 32) <> 0 Then k = ComCall(MemLongLong(Sink + 24), 6, MemLong(Sink + 32))
    ObjRelease MemLongLong(Sink + 24)
    k = FeRelease(Sink)
End Sub

Public Function FeRelease(ByVal This As LongLong) As Long
    FeRelease = AtomicAdd(MemLongLong(This + 8), -1)
    If FeRelease = 0 Then MemFree This
End Function

Public Function FeQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim lo As LongLong, hi As LongLong
    lo = MemLongLong(Iid): hi = MemLongLong(Iid + 8)
    MemLongLong(Out) = 0
    If Not (hi = TAIL And (lo = 0 Or lo = &H20400)) And lo <> &H0010000000000266^ Then FeQuery = E_NOINTERFACE: Exit Function
    MemLongLong(Out) = This
    FeQuery = EnumAddRef(This) And 0
End Function

' (The arguments stand the last one first.)
Public Function FeInvoke(ByVal This As LongLong, ByVal Id As Long, ByVal Iid As LongLong, ByVal Lcid As Long, ByVal Flags As Long, _
    ByVal Params As LongLong, ByVal Result As LongLong, ByVal Trouble1 As LongLong, ByVal WrongAt As LongLong) As Long
    Dim f As Feed, a As LongLong, why As Long
    If MemLongLong(This + 16) = 0 Then Exit Function
    Set f = FeedAt(MemLongLong(This + 16))
    a = MemLongLong(Params)
    On Error GoTo Failed
    If ProjectCarried Then
        ' (a message of what another thread did: it is seen by where the records stand)
        If ByMessage Then
            If Id = 15 Or Id = 16 Then f.CatchUp: Exit Function
        End If
    End If
    Select Case Id
    Case 15                                        ' WillMove
        If Not f.Leaving() Then MemLong(MemLongLong(a + 24 + 8)) = 4                      ' adStatusCancel
    Case 16                                        ' MoveComplete
        f.Arrived True
    Case 10                                        ' FieldChangeComplete
        f.Arrived False
    Case 12                                        ' RecordChangeComplete
        why = MemLong(a + 4 * 24 + 8)
        If why >= 4 And why <= 6 Then f.Arrived True Else If why <> 2 Then f.Arrived False
    Case 14                                        ' RecordsetChangeComplete
        If MemLong(a + 3 * 24 + 8) <> 9 Then f.Arrived True
    End Select
    Exit Function
Failed:
    EventEnd 1
End Function
