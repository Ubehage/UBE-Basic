Attribute VB_Name = "Kept"
' Objects that can be stored (compiler/DESIGN.md "Persistable classes"): the program's own of a class with Persistable = 1 (PersistableClass), and those
' of components, which have IPersistStreamInit or IPersistStream. What a class with Persistable = 1 writes of itself: how many bytes its PropertyBag
' has (4 bytes), then those (PropertyBag.Contents).
Option Explicit

Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_POINTER As Long = &H80004003
Private Const E_FAIL As Long = &H80004005
Private Const TAIL As LongLong = &H46000000000000C0^
Private Const INIT_LO As LongLong = &H101B4E077FD52380^            ' IPersistStreamInit
Private Const INIT_HI As LongLong = &H13C72E2B00082DAE^
Private Const BAG_LO As LongLong = &H11CE42CB37D84F60^             ' IPersistPropertyBag
Private Const BAG_HI As LongLong = &H51B84B00AA003581^

Private StreamTable(0 To 8) As LongLong
Private BagTable(0 To 6) As LongLong

' ---------------------------------------------------------------- the program's own

' A new object of such a class, after its Class_Initialize (ClassGen.WriteFresh).
Public Sub KeptBorn(ByVal Obj As LongLong)
    ObjectAt(Obj).RaiseInit
End Sub

Private Function ObjectAt(ByVal At As LongLong) As PersistableClass
    ObjAddRef At
    MemLongLong(VarPtr(ObjectAt)) = At
End Function

' O as one of the program's own that can be stored, else Nothing.
Private Function Own(ByVal O As Object) As PersistableClass
    Dim p As PersistableClass
    If Not TypeOf O Is PersistableClass Then Exit Function
    Set p = O
    If p.Persists Then Set Own = p
End Function

' ProjectClasses (CodeGen.WriteClassNames) has "=class=CLSID" and what makes a new object for each such class, "*CLSID" and its class info for each
' class of a component that the program names. The place of the one whose name begins with Front or ends with Back; 0: there is none.
Private Function EntryOf(ByVal Front As String, ByVal Back As String, ByRef Name As String) As LongLong
    Dim p As LongLong, k As LongLong
    p = ProjectClasses
    For k = 1 To MemLongLong(p)
        Name = StrTake(StrCopy(MemLongLong(p + 16 * k - 8)))
        If Left$(Name, Len(Front)) = Front And Right$(Name, Len(Back)) = Back Then EntryOf = MemLongLong(p + 16 * k): Exit Function
    Next
End Function

' The CLSID of the object O of the program's own, to the 16 bytes at Out.
Private Sub IdOf(ByVal O As Object, ByVal Out As LongLong)
    Dim nm As String
    If EntryOf("=" & LCase$(TypeName(O)) & "=", "", nm) = 0 Then RaiseNumber 330
    ReadGuid Mid$(nm, InStrRev(nm, "=") + 1), Out
End Sub

Private Function Written(ByVal P As PersistableClass) As Variant
    Dim bag As PropertyBag, b() As Byte, d() As Byte, n As Long
    Set bag = New PropertyBag
    P.RaiseWrite bag
    b = bag.Contents
    n = UBound(b) + 1
    ReDim d(0 To n + 3)
    MemLong(VarPtr(d(0))) = n
    If n > 0 Then MemCopy VarPtr(d(0)) + 4, VarPtr(b(0)), n
    Written = d
End Function

' The PropertyBag that Written's bytes at P are, of which there are N (or more).
Private Function BagOf(ByVal P As LongLong, ByVal N As LongLong) As PropertyBag
    Dim b() As Byte, size As Long
    Set BagOf = New PropertyBag
    If N < 4 Then RaiseNumber 5
    size = MemLong(P)
    If size < 0 Or size > N - 4 Then RaiseNumber 5
    If size = 0 Then Exit Function
    ReDim b(0 To size - 1)
    MemCopy VarPtr(b(0)), P + 4, size
    BagOf.Contents = b
End Function

' ---------------------------------------------------------------- for PropertyBag

' O as it is stored, Nothing: it cannot be.
Public Function KeptOf(ByVal O As Object) As KeptObject
    Dim p As PersistableClass, k As KeptObject, id(0 To 1) As LongLong
    If ObjForeign(ObjPtr(O)) Then
        If [@Handled]("@COM", "") Then
            Set KeptOf = FarKept(ObjPtr(O))
        End If
        Exit Function
    End If
    If [@Handled]("@KEPT", "") Then
        Set p = Own(O)
        If p Is Nothing Then Exit Function
        Set k = New KeptObject
        IdOf O, VarPtr(id(0))
        k.Lo = id(0): k.Hi = id(1)
        k.Data = Written(p)
        Set KeptOf = k
    End If
End Function

' A new object that is as the stored one was.
Public Function KeptBack(ByVal K As KeptObject) As Object
    Dim id As String, nm As String, p As LongLong, d() As Byte, g(0 To 1) As LongLong
    g(0) = K.Lo: g(1) = K.Hi
    id = LCase$(IdText(VarPtr(g(0))))
    d = K.Data
    If [@Handled]("@KEPT", "") Then
        p = EntryOf("=", "=" & id, nm)
        If p <> 0 Then
            ObjDefault p, VarPtr(KeptBack), 0
            ObjectAt(ObjPtr(KeptBack)).RaiseRead BagOf(VarPtr(d(0)), UBound(d) + 1)
            Exit Function
        End If
    End If
    If [@Handled]("@COM", "") Then
        p = EntryOf("*" & id, "", nm)
        If p <> 0 Then nm = StrTake(StrCopy(MemLongLong(p + 96))) Else nm = ""
        MemLongLong(VarPtr(KeptBack)) = FarBack(VarPtr(g(0)), nm, d)
        Exit Function
    End If
    RaiseNumber 429
End Function

Private Function IdText(ByVal At As LongLong) As String
    Dim k As Long
    For k = 1 To 16
        IdText = IdText & Right$("0" & Hex$(MemByte(At + (Asc(Mid$("DCBAFEHGIJKLMNOP", k, 1)) - 65))), 2)
        If k = 4 Or k = 6 Or k = 8 Or k = 10 Then IdText = IdText & "-"
    Next
End Function

' ---------------------------------------------------------------- those of components

Private Function Asked(ByVal Obj As LongLong, ByVal Lo As LongLong, ByVal Hi As LongLong) As LongLong
    Dim g(0 To 1) As LongLong
    g(0) = Lo: g(1) = Hi
    Asked = SysComQuery(Obj, VarPtr(g(0)))
End Function

Private Function FarKept(ByVal Obj As LongLong) As KeptObject
    Dim p As LongLong, s As LongLong, hr As Long, k As KeptObject, d() As Byte, n As LongLong, lo As LongLong, hi As LongLong, id(0 To 1) As LongLong
    lo = INIT_LO: hi = INIT_HI
    p = Asked(Obj, lo, hi)
    If p = 0 Then lo = &H109: hi = TAIL: p = Asked(Obj, lo, hi)
    If p = 0 Then Exit Function
    Set k = New KeptObject
    hr = ComCall(p, 3, VarPtr(id(0)))
    If hr >= 0 Then
        s = OleStream(0, 0)
        hr = ComCall(p, 6, s, 1)
    End If
    If hr >= 0 Then hr = ComCall(s, 5, 0, 1, VarPtr(n))
    If hr >= 0 Then hr = ComCall(s, 5, 0, 0, 0)
    If hr >= 0 Then
        d = ""
        If n > 0 Then
            ReDim d(0 To n - 1)
            If Not ReadAll(s, VarPtr(d(0)), n) Then hr = E_FAIL
        End If
    End If
    If s <> 0 Then ObjRelease s
    If hr < 0 Then Wrong hr, p, lo, hi
    ObjRelease p
    k.Lo = id(0): k.Hi = id(1)
    k.Data = d
    Set FarKept = k
End Function

' The error Hr of the interface P, which is let go.
Private Sub Wrong(ByVal Hr As Long, ByVal P As LongLong, ByVal Lo As LongLong, ByVal Hi As LongLong)
    On Error GoTo Failed
    ComFail Hr, P, Lo, Hi, 0
Failed:
    ObjRelease P
    RaisePending
End Sub

Private Function ReadAll(ByVal Stream As LongLong, ByVal At As LongLong, ByVal Count As LongLong) As Boolean
    Dim got As Long, n As LongLong
    Do While n < Count
        got = 0
        If ComCall(Stream, 3, At + n, CLng(Count - n), VarPtr(got)) < 0 Or got <= 0 Then Exit Function
        n = n + got
    Loop
    ReadAll = True
End Function

' The object of the class Clsid, whose component is in File ("": as it is registered), with what the bytes D say, counted.
Private Function FarBack(ByVal Clsid As LongLong, ByVal File As String, D() As Byte) As LongLong
    Dim hr As Long, p As LongLong, s As LongLong, lo As LongLong, hi As LongLong
    FarBack = SysComRaw("", Clsid, File, hr)
    If hr < 0 Then RaiseNumber 429
    lo = INIT_LO: hi = INIT_HI
    p = Asked(FarBack, lo, hi)
    If p = 0 Then lo = &H109: hi = TAIL: p = Asked(FarBack, lo, hi)
    If p = 0 Then ObjRelease FarBack: RaiseNumber 330
    If UBound(D) >= 0 Then s = OleStream(VarPtr(D(0)), UBound(D) + 1) Else s = OleStream(0, 0)
    hr = ComCall(p, 5, s)
    ObjRelease s
    If hr < 0 Then ObjRelease FarBack: Wrong hr, p, lo, hi
    ObjRelease p
    lo = Asked(FarBack, &H20400, TAIL)                 ' IDispatch
    If lo <> 0 Then ObjRelease FarBack: FarBack = lo
End Function

' ---------------------------------------------------------------- what a component gives others: IPersistStreamInit and IPersistPropertyBag of its
' own objects. This is a small object of its own (SysServe.SideNew).

Public Sub KeptReady()
    StreamTable(0) = AddressOf SideQuery: StreamTable(1) = AddressOf EnumAddRef: StreamTable(2) = AddressOf EnumRelease
    StreamTable(3) = AddressOf KsId: StreamTable(4) = AddressOf KsDirty: StreamTable(5) = AddressOf KsLoad: StreamTable(6) = AddressOf KsSave
    StreamTable(7) = AddressOf KsSize: StreamTable(8) = AddressOf KsNew
    BagTable(0) = StreamTable(0): BagTable(1) = StreamTable(1): BagTable(2) = StreamTable(2): BagTable(3) = StreamTable(3)
    BagTable(4) = StreamTable(8): BagTable(5) = AddressOf KbLoad: BagTable(6) = AddressOf KbSave
    ServeKept = AddressOf KeptAsk
End Sub

' SysServe.AskMore asks: the interface Iid of the object At.
Public Function KeptAsk(ByVal At As LongLong, ByVal Info As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim o As Object, t As LongLong
    KeptAsk = E_NOINTERFACE
    Select Case MemLongLong(Iid + 8)
    Case TAIL: If MemLongLong(Iid) = &H109 Or MemLongLong(Iid) = &H10C Then t = VarPtr(StreamTable(0))          ' IPersistStream, IPersist
    Case INIT_HI: If MemLongLong(Iid) = INIT_LO Then t = VarPtr(StreamTable(0))
    Case BAG_HI: If MemLongLong(Iid) = BAG_LO Then t = VarPtr(BagTable(0))
    End Select
    If t = 0 Then Exit Function
    ObjAddRef At
    MemLongLong(VarPtr(o)) = At
    If Own(o) Is Nothing Then Exit Function
    MemLongLong(Out) = SideNew(t, At, Info)
    KeptAsk = 0
End Function

Private Function Mine(ByVal This As LongLong) As PersistableClass
    Set Mine = ObjectAt(MemLongLong(This + 16))
End Function

Public Function KsId(ByVal This As LongLong, ByVal Out As LongLong) As Long
    If Out = 0 Then KsId = E_POINTER: Exit Function
    On Error GoTo Failed
    IdOf Mine(This), Out
    Exit Function
Failed:
    KsId = ComTell(0, 0)
End Function

Public Function KsDirty(ByVal This As LongLong) As Long
    KsDirty = IIf(Mine(This).IsChanged, 0, 1)
End Function

Public Function KsNew(ByVal This As LongLong) As Long
    On Error GoTo Failed
    Mine(This).RaiseInit
    Exit Function
Failed:
    KsNew = ComTell(0, 0)
End Function

Public Function KsLoad(ByVal This As LongLong, ByVal Stream As LongLong) As Long
    Dim n As Long, d() As Byte
    If Stream = 0 Then KsLoad = E_POINTER: Exit Function
    On Error GoTo Failed
    KsLoad = E_FAIL
    If Not ReadAll(Stream, VarPtr(n), 4) Then Exit Function
    If n < 0 Then Exit Function
    ReDim d(0 To n + 3)
    MemLong(VarPtr(d(0))) = n
    If n > 0 Then If Not ReadAll(Stream, VarPtr(d(0)) + 4, n) Then Exit Function
    Mine(This).RaiseRead BagOf(VarPtr(d(0)), n + 4)
    KsLoad = 0
    Exit Function
Failed:
    KsLoad = ComTell(0, 0)
End Function

Public Function KsSave(ByVal This As LongLong, ByVal Stream As LongLong, ByVal Clean As Long) As Long
    Dim d() As Byte, put As Long
    If Stream = 0 Then KsSave = E_POINTER: Exit Function
    On Error GoTo Failed
    d = Written(Mine(This))
    KsSave = ComCall(Stream, 4, VarPtr(d(0)), UBound(d) + 1, VarPtr(put))
    If KsSave < 0 Then Exit Function
    KsSave = 0
    If Clean <> 0 Then Mine(This).IsChanged = False
    Exit Function
Failed:
    KsSave = ComTell(0, 0)
End Function

Public Function KsSize(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim d() As Byte
    If Out = 0 Then KsSize = E_POINTER: Exit Function
    On Error GoTo Failed
    d = Written(Mine(This))
    MemLongLong(Out) = UBound(d) + 1
    Exit Function
Failed:
    KsSize = ComTell(0, 0)
End Function

Public Function KbLoad(ByVal This As LongLong, ByVal Bag As LongLong, ByVal Log As LongLong) As Long
    Dim b As FarBag
    If Bag = 0 Then KbLoad = E_POINTER: Exit Function
    On Error GoTo Failed
    Set b = New FarBag
    b.Start Bag, Log, False
    Mine(This).RaiseRead b
    b.Finish
    Exit Function
Failed:
    KbLoad = ComTell(0, 0)
    If Not b Is Nothing Then b.Finish
End Function

Public Function KbSave(ByVal This As LongLong, ByVal Bag As LongLong, ByVal Clean As Long, ByVal All As Long) As Long
    Dim b As FarBag
    If Bag = 0 Then KbSave = E_POINTER: Exit Function
    On Error GoTo Failed
    Set b = New FarBag
    b.Start Bag, 0, All <> 0
    Mine(This).RaiseWrite b
    b.Finish
    If Clean <> 0 Then Mine(This).IsChanged = False
    Exit Function
Failed:
    KbSave = ComTell(0, 0)
    If Not b Is Nothing Then b.Finish
End Function
