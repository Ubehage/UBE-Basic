Attribute VB_Name = "Late"
' Late binding (compiler/DESIGN.md "Late binding"): members of an Object or of an object in a Variant, found by name when
' the program runs. The compiler writes for every class a table of the members the program calls so, with an adapter for
' each that takes its arguments as Variants. All addresses here are LongLongs:
'   a class info holds at +56 the address of its table: +0 the number of members, +8 the default member, +16 the
'   enumerator (Attribute VB_UserMemId = -4), +24 the members in the order of their hashes;
'   a member: +0 its class info, +8 its name in lower case, +16 the hash of the name, +24 what a call uses (a Sub or
'   Function), +32 its Get, +40 its Let, +48 its Set (0: it has none);
'   one of these: +0 the adapter, +8 the number of parameters (without the value of a Let or Set), +16 how many of them
'   must be given, +24 LF_ flags, +32 the parameters' names in lower case; or, where +0 is 0, a use that is refused: +8 the number of the
'   error, +16 1: a value that is no number is error 13 before that, 2: a missing index error 385, 3: a value that is no object 13, +32 the property's name or 0;
'   a place that calls: +0 the name, +8 its hash, +16 the member found last (its class info tells for which class: one
'   address, so that threads may look and store without a lock), +24 the name as it is written.
' An object of another program (ObjForeign) is called through COM instead (SysCom), where names may count their letters' case.
' The arguments are addresses of Variants, 0 for one left out; the value of a Let or Set comes after them. A Variant that
' refers to a variable (VariantRefs) is one given ByRef, any other a temporary whose contents may be taken.
Option Explicit

Private Const CI_LATE As Long = 56
Private Const CI_BASES As Long = 32          ' how many classes and interfaces it has; 32 further on {class info, offset} of the first
Private Const LT_COUNT As Long = 0
Private Const LT_DEFAULT As Long = 8
Private Const LT_ENUM As Long = 16
Private Const LT_FIRST As Long = 24
Private Const LR_NAME As Long = 8
Private Const LR_HASH As Long = 16
Private Const LR_METHOD As Long = 24
Private Const LR_GET As Long = 32
Private Const LR_LET As Long = 40
Private Const LR_SET As Long = 48
Private Const LD_PARAMS As Long = 8
Private Const LD_REQUIRED As Long = 16
Private Const LD_FLAGS As Long = 24
Private Const LD_NAMES As Long = 32
Private Const LF_PARAMARRAY As Long = 1
Private Const LF_SUB As Long = 2             ' gives no value
Private Const LF_FIELD As Long = 4           ' a Public variable
Private Const LF_LIBRARY As Long = 8         ' a member of the library's, not of a class of the program
Private Const LF_OBJECT As Long = 16         ' a Let that takes an object: it gets the object, any other the value of its default member
Private Const LF_OWN As Long = 32            ' a property of VB6's own forms, controls and objects
Private Const LF_GIVES As Long = 64          ' a Get of an object
Private Const LF_CONTROL As Long = 128       ' a control of a form
Private Const LF_NOTHING As Long = 256       ' a Sub of VB6's own objects: error 438 where a value is wanted
Private Const LF_TOOMANY As Long = 65536     ' this many times: the error of an index too many (0: what the member gives takes it; 1: it counts for nothing)

' What a call wants (VbCallType): a method and a Get may both be taken.
Private Const LK_METHOD As Long = 1
Private Const LK_GET As Long = 2
Private Const LK_READ As Long = 3
Private Const LK_LET As Long = 4
Private Const LK_SET As Long = 8
Private Const LK_BYNAME As Long = 16         ' CallByName: the member itself or an error

' The block of a new thread and the result in its record (Runtime "CallNew")
Private Const TA_COUNT As Long = 8
Private Const TA_SITE As Long = 16
Private Const TA_NAMES As Long = 24
Private Const TA_ARGS As Long = 32
Private Const TR_RESULT As Long = 32

Private Const VT_NULL As Long = 1
Private Const VT_LONG As Long = 3
Private Const VT_STRING As Long = 8
Private Const VT_OBJECT As Long = 9
Private Const VT_ERROR As Long = 10
Private Const VT_VARIANT As Long = 12
Private Const VT_DECIMAL As Long = 14
Private Const VT_RECORD As Long = 36
Private Const VT_ARRAY As Long = 8192
Private Const VT_BYREF As Long = 16384
Private Const MISSING As Long = &H80020004
' in the second half of a Variant's type word: its array of objects came from another program and has no other owner, so it becomes one of the class
' that a parameter wants (SysCom.ArgIn, LateRef)
Public Const LOOSE_ARRAY As Long = 1

Private Const MAX_DEPTH As Long = 200        ' default members that give objects with default members
Private Const ROOM As Long = 62

Private Type Box
    Word As LongLong
    Value As LongLong
    More As LongLong
End Type
Private Type Places
    A(0 To 63) As LongLong
End Type
Private Type Boxes
    B(0 To 7) As Box
End Type

Private Function VtOf(ByVal V As LongLong) As Long
    VtOf = MemInteger(V) And &H7FFF&
End Function

Private Function IsRef(ByVal V As LongLong) As Boolean
    IsRef = (MemInteger(V) And VT_BYREF) <> 0
End Function

' The object that P points into (one of its interfaces): where it starts.
Private Function StartOf(ByVal P As LongLong) As LongLong
    StartOf = P - MemLongLong(MemLongLong(P) - 8)
End Function

Private Function TableOf(ByVal Start As LongLong) As LongLong
    TableOf = MemLongLong(MemLongLong(MemLongLong(Start) - 16) + CI_LATE)
End Function

' ---------------------------------------------------------------- finding the member

' The hash of a name in lower case (CodeGen.LateHash is the same).
Private Function HashOf(ByVal Name As LongLong) As LongLong
    Dim h As Long, k As LongLong
    For k = 0 To StrLenB(Name) - 2 Step 2
        h = ((h And &HFFFFFF) * 33 + (MemInteger(Name + k) And &HFFFF&)) And &HFFFFFFF
    Next
    HashOf = h
End Function

Private Function SameName(ByVal A As LongLong, ByVal B As LongLong) As Boolean
    Dim n As LongLong, k As LongLong
    n = StrLenB(A)
    If n <> StrLenB(B) Then Exit Function
    For k = 0 To n - 2 Step 2
        If MemInteger(A + k) <> MemInteger(B + k) Then Exit Function
    Next
    SameName = True
End Function

' The member Name (in lower case, with its hash) of the class with the table Table, or 0; "" is the default member.
Private Function Member(ByVal Table As LongLong, ByVal Name As LongLong, ByVal Hash As LongLong) As LongLong
    Dim k As LongLong
    If StrLenB(Name) = 0 Then Member = MemLongLong(Table + LT_DEFAULT): Exit Function
    k = Position(Table, Name, Hash)
    If k >= 0 Then Member = MemLongLong(Table + LT_FIRST + 8 * k)
End Function

' Its number in the table, or -1.
Private Function Position(ByVal Table As LongLong, ByVal Name As LongLong, ByVal Hash As LongLong) As LongLong
    Dim lo As LongLong, hi As LongLong, k As LongLong, r As LongLong
    Position = -1
    hi = MemLongLong(Table + LT_COUNT)
    Do While lo < hi
        k = (lo + hi) \ 2
        If MemLongLong(MemLongLong(Table + LT_FIRST + 8 * k) + LR_HASH) < Hash Then lo = k + 1 Else hi = k
    Loop
    hi = MemLongLong(Table + LT_COUNT)
    Do While lo < hi
        r = MemLongLong(Table + LT_FIRST + 8 * lo)
        If MemLongLong(r + LR_HASH) <> Hash Then Exit Do
        If SameName(MemLongLong(r + LR_NAME), Name) Then Position = lo: Exit Function
        lo = lo + 1
    Loop
End Function

' The member of the object that starts at P, or 0. Of what a form sees of a UserControl its own members come first, then those of the
' UserControl inside: P is moved to that. A UserControl itself also has what its class gets from std-lib's, which only its table does not say.
Private Function Find(ByRef P As LongLong, ByVal Name As LongLong, ByVal Hash As LongLong) As LongLong
    Dim q As LongLong, r As LongLong
    Find = Member(TableOf(P), Name, Hash)
    If Find <> 0 Then
        ' (Default, Cancel and Align: a UserControl's own member of that name is before them. CodeGen.MemberOwner)
        Select Case StrLenB(Name)
        Case 10, 12, 14
            q = ObjInside(P)
            If q = 0 Then Exit Function
            Select Case StrTake(StrCopy(Name))
            Case "default", "cancel", "align"
                r = Member(TableOf(q), Name, Hash)
                If r <> 0 Then P = q: Find = r
            End Select
        End Select
        Exit Function
    End If
    q = ObjInside(P)
    If q <> 0 Then
        P = q
        Find = Member(TableOf(P), Name, Hash)
        Exit Function
    End If
    If StrLenB(Name) = 0 Then Exit Function
    q = MemLongLong(MemLongLong(P) - 16)
    If MemLongLong(q + CI_BASES) = 0 Then Exit Function
    If MemLongLong(q + CI_BASES + 40) <> 0 Then Exit Function
    ' (not of another class: what that hides of its base's members has to stay hidden)
    If StrTake(StrCopy(MemLongLong(MemLongLong(q + CI_BASES + 32)))) = "UserControl" Then Find = Member(MemLongLong(MemLongLong(q + CI_BASES + 32) + CI_LATE), Name, Hash)
End Function

' The ActiveX control of the object that starts at P, which has no such member itself. An error: it is none. In a program with threads it is counted.
Private Function ControlOf(ByVal P As LongLong) As LongLong
    Dim k As Long
    If HostInside <> 0 Then k = ComCall(HostInside, -1, P, VarPtr(ControlOf))
    If ControlOf <> 0 Then Exit Function
    ' (Ambient is what the container answers: VB6's forms say 445)
    If SameName(MemLongLong(MemLongLong(MemLongLong(P) - 16)), StrPtr("AmbientProperties")) Then RaiseNumber 445
    RaiseNumber 438
End Function

' SysComCall (Name 0: SysComDefault) for such a control, which is given back then.
Private Sub CallControl(ByVal Far As LongLong, ByVal Name As LongLong, ByVal Kind As Long, ByVal Args As LongLong, ByVal Count As Long, _
    ByVal Names As LongLong, ByVal NameCount As Long, ByVal Out As LongLong)
    On Error GoTo Failed
    If Name <> 0 Then SysComCall Far, Name, Kind, Args, Count, Names, NameCount, Out Else SysComDefault Far, Kind, Args, Count, NameCount, Out
    ObjRelease Far
    Exit Sub
Failed:
    ObjRelease Far
    RaisePending
End Sub

Private Function EachControl(ByVal Far As LongLong) As LongLong
    On Error GoTo Failed
    EachControl = SysComEach(Far)
    ObjRelease Far
    Exit Function
Failed:
    ObjRelease Far
    RaisePending
End Function

' Invoke for the object inside another one, which is held meanwhile.
Private Sub InvokeInside(ByVal P As LongLong, ByVal R As LongLong, ByVal Kind As Long, ByVal Args As LongLong, ByVal Count As Long, _
    ByVal Names As LongLong, ByVal NameCount As Long, ByVal Out As LongLong, ByVal Depth As Long)
    ObjAddRef P
    If ProjectCarried Then InsideDone
    On Error GoTo Failed
    Invoke P, R, Kind, Args, Count, Names, NameCount, Out, Depth
    ObjRelease P
    Exit Sub
Failed:
    ObjRelease P
    RaisePending
End Sub

' ---------------------------------------------------------------- calls

' Obj.Name(Args): Site is the place that calls. Count arguments, the last NameCount of them with the names at Names (in lower case,
' and after those all of them again as they are written). Out (which holds nothing) gets the result.
Public Sub LateCall(ByVal Obj As LongLong, ByVal Site As LongLong, ByVal Kind As Long, ByVal Args As LongLong, _
    ByVal Count As Long, ByVal Names As LongLong, ByVal NameCount As Long, ByVal Out As LongLong)
    Dim p As LongLong, ci As LongLong, r As LongLong, q As LongLong
    If Obj = 0 Then RaiseNumber 91
    ' (an element of an array of a class may be what stands for an object of others)
    If ServeStand <> 0 Then Obj = ObjReal(Obj)
    If ObjForeign(Obj) Then
        SysComCall Obj, MemLongLong(Site + 24), Kind, Args, Count, Names + 8 * NameCount, NameCount, Out
        Exit Sub
    End If
    p = StartOf(Obj)
    ci = MemLongLong(MemLongLong(p) - 16)
    r = MemLongLong(Site + 16)
    If r <> 0 Then
        If MemLongLong(r) <> ci Then r = 0
    End If
    If r = 0 Then
        q = p
        r = Find(p, MemLongLong(Site), MemLongLong(Site + 8))
        If ProjectCarried Then If r = 0 Then InsideDone
        If ProjectCarried Then If r = 0 Then CallControl ControlOf(q), MemLongLong(Site + 24), Kind, Args, Count, Names + 8 * NameCount, NameCount, Out: Exit Sub
        If r = 0 Then SysComCall ControlOf(q), MemLongLong(Site + 24), Kind, Args, Count, Names + 8 * NameCount, NameCount, Out: Exit Sub
        If p <> q Then InvokeInside p, r, Kind, Args, Count, Names, NameCount, Out, 0: Exit Sub
        MemLongLong(Site + 16) = r
    End If
    Invoke p, r, Kind, Args, Count, Names, NameCount, Out, IIf(StrLenB(MemLongLong(Site)) = 0, 1, 0)
End Sub

' CallNew Obj.Name(Args), with what LateCall takes: the new thread gets a copy of every argument, starts at Entry and makes the
' call with LateRun. In the block (Runtime.ThreadArgs) are the object, the arguments and how many of them have names.
Public Function LateStart(ByVal Entry As LongLong, ByVal Obj As LongLong, ByVal Site As LongLong, ByVal Args As LongLong, _
    ByVal Count As Long, ByVal Names As LongLong, ByVal NameCount As Long) As Thread
    Dim b As LongLong, k As Long, p As LongLong
    If ObjForeign(Obj) Then RaiseNumber 5            ' (it belongs to its own thread)
    b = ThreadArgs(Count + 2)
    On Error GoTo Failed
    MemLongLong(b + TA_SITE) = Site
    MemLongLong(b + TA_NAMES) = Names
    ObjAddRef Obj
    MemLongLong(b + TA_ARGS) = VT_OBJECT
    MemLongLong(b + TA_ARGS + 8) = Obj
    For k = 1 To Count
        p = MemLongLong(Args + 8 * (k - 1))
        If p = 0 Then
            MemLongLong(b + TA_ARGS + 24 * k) = VT_ERROR
            MemLongLong(b + TA_ARGS + 24 * k + 8) = MISSING
        Else
            VarCopy b + TA_ARGS + 24 * k, p
        End If
    Next
    MemLongLong(b + TA_ARGS + 24 * k) = VT_LONG
    MemLongLong(b + TA_ARGS + 24 * k + 8) = NameCount
    On Error GoTo 0
    Set LateStart = ThreadStart(Entry, b, 0, 0)      ' (which frees the block when it fails)
    Exit Function
Failed:
    ThreadArgsFree b
    RaisePending
End Function

' On the new thread: the call. Its result goes into the thread's record.
Public Sub LateRun(ByVal Block As LongLong)
    Dim list As LongLong, k As Long, n As Long, a As LongLong
    n = MemLongLong(Block + TA_COUNT) - 2
    list = MemAlloc(8 * n + 8)
    On Error GoTo Failed
    For k = 1 To n
        a = Block + TA_ARGS + 24 * k
        If MemInteger(a) = VT_ERROR Then If MemLong(a + 8) = MISSING Then a = 0
        MemLongLong(list + 8 * (k - 1)) = a
    Next
    LateCall MemLongLong(Block + TA_ARGS + 8), MemLongLong(Block + TA_SITE), LK_METHOD, list, n, MemLongLong(Block + TA_NAMES), _
        MemLong(Block + TA_ARGS + 24 * (n + 1) + 8), MemLongLong(Block) + TR_RESULT
    MemFree list
    Exit Sub
Failed:
    MemFree list
    RaisePending
End Sub

' The member R of the object that starts at P, used as Kind says.
Private Sub Invoke(ByVal P As LongLong, ByVal R As LongLong, ByVal Kind As Long, ByVal Args As LongLong, ByVal Count As Long, _
    ByVal Names As LongLong, ByVal NameCount As Long, ByVal Out As LongLong, ByVal Depth As Long)
    Dim d As LongLong, g As LongLong
    If Depth > MAX_DEPTH Then RaiseNumber 28         ' an object that gives itself
    g = MemLongLong(R + LR_METHOD)
    Select Case Kind And 15
    Case LK_METHOD
        d = g
        If d = 0 Then
            If IsField(R) Then RaiseNumber 438
            NoSuchUse R
        End If
    Case LK_GET, LK_READ
        d = MemLongLong(R + LR_GET)
        If g <> 0 And (Kind And LK_METHOD) <> 0 Then d = g
        If d = 0 Then NoSuchUse R
        If (Kind And (15 Or LK_BYNAME)) = LK_READ And (MemLongLong(d + LD_FLAGS) And LF_NOTHING) <> 0 Then RaiseNumber 438
    Case LK_LET, LK_SET
        If (Kind And 15) = LK_SET Then
            d = MemLongLong(R + LR_SET)
            If VtOf(MemLongLong(Args + 8 * Count)) <> VT_OBJECT Then
                If (Kind And LK_BYNAME) = 0 Then RaiseNumber 424
                If d <> 0 Then RaiseNumber 13
                If IsField(R) Then RaiseNumber 451
                NoSuchUse R
            End If
        Else
            d = MemLongLong(R + LR_LET)
            If VtOf(MemLongLong(Args + 8 * Count)) >= VT_OBJECT Then If LetsObject(d, MemLongLong(Args + 8 * Count)) Then InvokeValue P, R, Kind, Args, Count, Names, NameCount, Out, Depth: Exit Sub
        End If
        If g = 0 Then g = MemLongLong(R + LR_GET)
        If d = 0 Then
            NoStore P, R, g, Kind, Args, Count, Names, NameCount, Out, Depth
            Exit Sub
        End If
    Case Else
        RaiseNumber 438
    End Select
    If MemLongLong(d) = 0 Then Refuse d, Args, Count, Kind
    If Count > MemLongLong(d + LD_PARAMS) And (MemLongLong(d + LD_FLAGS) And LF_PARAMARRAY) = 0 Then
        If (Kind And 15) = LK_SET And (MemLongLong(d + LD_FLAGS) And LF_OWN) <> 0 Then IndexError 385, Kind
        If TooMany(IIf(g <> 0, g, d), Kind, Depth) Then Run P, d, Args, 0, Names, 0, Kind, Out: Exit Sub
        ' arguments after a member that takes none are for what it gives
        If MemLongLong(d + LD_PARAMS) <> 0 Or Kind = (LK_METHOD Or LK_BYNAME) Then RaiseNumber 450
        If g = 0 Then g = d
        If (MemLongLong(g + LD_FLAGS) And LF_SUB) <> 0 Then RaiseNumber 450
        OnResult P, g, 0, 0, Kind, Args, Count, Names, NameCount, Out, Depth
        Exit Sub
    End If
    Run P, d, Args, Count, Names, NameCount, Kind, Out
End Sub

' The member D has got more arguments than it takes: its own error, or (True) they count for nothing. Depth: it is used as the default
' member (385 is 344 then).
Private Function TooMany(ByVal D As LongLong, ByVal Kind As Long, ByVal Depth As Long) As Boolean
    Dim n As Long
    n = MemLongLong(D + LD_FLAGS) \ LF_TOOMANY
    If n = 385 And Depth > 0 Then n = 344
    If n = 1 Then
        TooMany = (Kind And LK_READ) <> 0
        If Not TooMany And (Kind And LK_BYNAME) <> 0 Then RaiseNumber 450
    ElseIf n <> 0 Then
        IndexError n, Kind
    End If
End Function

' The value at V is an object, of which the Let D takes the value.
Private Function LetsObject(ByVal D As LongLong, ByVal V As LongLong) As Boolean
    Dim b As Box
    If D = 0 Then Exit Function
    If MemLongLong(D) = 0 Or (MemLongLong(D + LD_FLAGS) And LF_OBJECT) <> 0 Then Exit Function
    If IsRef(V) Then V = VarView(V, VarPtr(b))
    LetsObject = (VtOf(V) = VT_OBJECT)
    If LetsObject Then If MemLongLong(V + 8) = 0 Then RaiseNumber 13
End Function

' Invoke with the value of that object.
Private Sub InvokeValue(ByVal P As LongLong, ByVal R As LongLong, ByVal Kind As Long, ByVal Args As LongLong, ByVal Count As Long, _
    ByVal Names As LongLong, ByVal NameCount As Long, ByVal Out As LongLong, ByVal Depth As Long)
    Dim t As Box
    LateReadValue VarPtr(t), MemLongLong(Args + 8 * Count)
    On Error GoTo Failed
    MemLongLong(Args + 8 * Count) = VarPtr(t)
    Invoke P, R, Kind, Args, Count, Names, NameCount, Out, Depth
    VarFree VarPtr(t)
    Exit Sub
Failed:
    VarFree VarPtr(t)
    RaisePending
End Sub

' The use D of a member is always an error. (VB6 names the property, but not to CallByName.)
Private Sub Refuse(ByVal D As LongLong, ByVal Args As LongLong, ByVal Count As Long, ByVal Kind As Long)
    Dim b As Box, fits As Boolean, n As Long, s As String, x As Long
    x = MemLongLong(D + LD_REQUIRED)
    If x = 1 Then fits = VarToBoolean(LateView(MemLongLong(Args + 8 * Count), VarPtr(b)), 0, 0)
    If x = 3 And Count = 0 Then If VtOf(LateView(MemLongLong(Args + 8 * Count), VarPtr(b))) <> VT_OBJECT Then RaiseNumber 13
    If x <> 2 Then x = 0 Else x = 1: If Count = 0 Then IndexError 385, Kind
    n = MemLongLong(D + LD_PARAMS)
    If Count > x Then
        x = MemLongLong(D + LD_FLAGS) \ LF_TOOMANY
        ' (451 for Err.LastDllError, but not by CallByName)
        If x <> 0 And (x <> 451 Or (Kind And LK_BYNAME) = 0) Then IndexError x, Kind
    End If
    If (Kind And LK_BYNAME) = 0 And MemLongLong(D + LD_NAMES) <> 0 Then
        Select Case n
        Case 382: s = "cannot be set at run time"
        Case 393: s = "cannot be read at run time"
        Case 394: s = "is write-only"
        Case Else: s = "is read-only"
        End Select
        ErrSet n, "", "'" & StrTake(StrCopy(MemLongLong(D + LD_NAMES))) & "' property " & s
        RaisePending
    End If
    RaiseNumber n
End Sub

' An index for a property of VB6's own objects that has none, or none for one that needs it. (CallByName: the general text.)
Private Sub IndexError(ByVal Number As Long, ByVal Kind As Long)
    If (Kind And LK_BYNAME) = 0 Then
        If Number = 385 Then
            ErrSet 385, "", "Must specify index when using property array": RaisePending
        ElseIf Number = 344 Then
            ErrSet 344, "", "Must specify index for object array": RaisePending
        End If
    End If
    RaiseNumber Number
End Sub

' The member R cannot be used in this way: a Get of a method, a call of a property. In VB6 its own objects answer 438, those of the program 450.
Private Sub NoSuchUse(ByVal R As LongLong)
    Dim d As LongLong
    d = MemLongLong(R + LR_LET)
    ' (Forms.Count: 380 for everything but reading it)
    If d <> 0 Then If MemLongLong(d) = 0 And MemLongLong(d + LD_PARAMS) = 380 Then RaiseNumber 380
    RaiseNumber IIf(OfLibrary(R), 438, 450)
End Sub

Private Function OfLibrary(ByVal R As LongLong) As Boolean
    Dim use As Long, d As LongLong
    For use = LR_METHOD To LR_SET Step 8
        d = MemLongLong(R + use)
        If d <> 0 Then OfLibrary = (MemLongLong(d + LD_FLAGS) And LF_LIBRARY) <> 0: Exit Function
    Next
End Function

Private Function IsField(ByVal R As LongLong) As Boolean
    Dim g As LongLong
    g = MemLongLong(R + LR_GET)
    If g <> 0 Then IsField = (MemLongLong(g + LD_FLAGS) And LF_FIELD) <> 0
End Function

' NoStore: the number of the error, 0: what G gives is asked, below 0: that too, with the value of the object at V.
Private Function StoreError(ByVal P As LongLong, ByVal R As LongLong, ByVal G As LongLong, ByVal Kind As Long, ByVal V As LongLong, ByVal Count As Long) As Long
    Dim method As Boolean, own As Boolean, flags As Long, params As Long
    method = MemLongLong(R + LR_METHOD) <> 0
    own = OfLibrary(R)
    StoreError = 438
    If G <> 0 Then flags = MemLongLong(G + LD_FLAGS): params = MemLongLong(G + LD_PARAMS)
    If own Then
        ' (a property of a form or control that gives an object passes the value on to it)
        If (Kind And LK_SET) <> 0 Or (method And (Count = 0 Or (flags And LF_NOTHING) <> 0)) Then Exit Function
        If (Kind And LK_BYNAME) <> 0 And G <> 0 And (flags And LF_GIVES) = 0 Then Exit Function
    End If
    If (Kind And 15) = LK_SET Then
        If method And MemLongLong(TableOf(P) + LT_DEFAULT) = R Then Exit Function
        If (flags And LF_CONTROL) <> 0 Then Exit Function
        StoreError = 450
        If IsField(R) Then StoreError = 451
        Exit Function
    End If
    If (Kind And LK_BYNAME) <> 0 And Not own And G <> 0 Then
        If IsField(R) And (flags And LF_GIVES) <> 0 Then
            If VtOf(MemLongLong(V)) = VT_OBJECT Then StoreError = -1: Exit Function
        Else
            If method Or MemLongLong(R + LR_SET) <> 0 Then
                StoreError = 450
            ElseIf (flags And LF_GIVES) = 0 Then
                StoreError = 451
            End If
            Exit Function
        End If
    End If
    If G <> 0 Then
        If (flags And LF_SUB) <> 0 Then
            If Count > 0 And Count <= params Then StoreError = 451: Exit Function
        ElseIf MemLongLong(G + LD_REQUIRED) <= Count Then
            StoreError = 0
            Exit Function
        ElseIf own And flags \ LF_TOOMANY <> 450 Then
            Exit Function
        End If
    End If
    StoreError = 450
End Function

' A Let or Set of the member R that has none: the value of a Let is for the default member of the object that the member
' gives (G: its Function or Get, or 0).
Private Sub NoStore(ByVal P As LongLong, ByVal R As LongLong, ByVal G As LongLong, ByVal Kind As Long, ByVal Args As LongLong, _
    ByVal Count As Long, ByVal Names As LongLong, ByVal NameCount As Long, ByVal Out As LongLong, ByVal Depth As Long)
    Dim n As Long
    n = StoreError(P, R, G, Kind, Args + 8 * Count, Count)
    If n < 0 Then InvokeValue P, R, Kind, Args, Count, Names, NameCount, Out, Depth: Exit Sub
    If n <> 0 Then RaiseNumber n
    If Count > MemLongLong(G + LD_PARAMS) Then If TooMany(G, Kind, Depth) Then RaiseNumber 451
    If MemLongLong(G + LD_PARAMS) = 0 And Count > 0 Then
        ' (the arguments are for what a member without any gives: o.Controls(1) = 5)
        OnResult P, G, 0, 0, Kind, Args, Count, Names, NameCount, Out, Depth
        Exit Sub
    End If
    OnResult P, G, Args, Count, Kind, Args + 8 * Count, 0, Names, NameCount, Out, Depth
End Sub

' What G gives with the arguments First is an object, whose default member is used with the arguments Args; or, to be read,
' an array with that element. The names belong to the arguments that are there.
Private Sub OnResult(ByVal P As LongLong, ByVal G As LongLong, ByVal First As LongLong, ByVal FirstCount As Long, ByVal Kind As Long, _
    ByVal Args As LongLong, ByVal Count As Long, ByVal Names As LongLong, ByVal NameCount As Long, ByVal Out As LongLong, ByVal Depth As Long)
    Dim t As Box, d As Long
    If FirstCount <> 0 Then d = NameCount: NameCount = 0
    Run P, G, First, FirstCount, Names, d, Kind And LK_BYNAME, VarPtr(t)
    On Error GoTo Failed
    If VtOf(VarPtr(t)) = VT_OBJECT Then
        UseDefault t.Value, Kind, Args, Count, Names, NameCount, Out, Depth + 1
    ElseIf VtOf(VarPtr(t)) >= VT_ARRAY And (Kind And LK_READ) <> 0 And NameCount = 0 Then
        ReadElement VarPtr(t), Args, Count, Out
    Else
        If (MemLongLong(G + LD_FLAGS) And LF_OWN) <> 0 Then IndexError 385, Kind
        RaiseNumber 451
    End If
    VarFree VarPtr(t)
    Exit Sub
Failed:
    VarFree VarPtr(t)
    RaisePending
End Sub

' The default member of the object Obj.
Private Sub UseDefault(ByVal Obj As LongLong, ByVal Kind As Long, ByVal Args As LongLong, ByVal Count As Long, _
    ByVal Names As LongLong, ByVal NameCount As Long, ByVal Out As LongLong, ByVal Depth As Long)
    Dim p As LongLong, r As LongLong, q As LongLong
    If Obj = 0 Then RaiseNumber 91
    If ObjForeign(Obj) Then SysComDefault Obj, Kind, Args, Count, NameCount, Out: Exit Sub
    p = StartOf(Obj)
    r = MemLongLong(TableOf(p) + LT_DEFAULT)
    If r = 0 Then
        q = p
        p = ObjInside(p)
        If p <> 0 Then r = MemLongLong(TableOf(p) + LT_DEFAULT)
        If ProjectCarried Then If r = 0 Then InsideDone
        If ProjectCarried Then If r = 0 Then CallControl ControlOf(q), 0, Kind, Args, Count, 0, NameCount, Out: Exit Sub
        If r = 0 Then SysComDefault ControlOf(q), Kind, Args, Count, NameCount, Out: Exit Sub
        InvokeInside p, r, Kind, Args, Count, Names, NameCount, Out, Depth
        Exit Sub
    End If
    Invoke p, r, Kind, Args, Count, Names, NameCount, Out, Depth
End Sub

' ---------------------------------------------------------------- the arguments

' The argument A was left out: it is not there, or it is the missing argument of the caller handed on.
Private Function LeftOut(ByVal A As LongLong) As Boolean
    If A = 0 Then LeftOut = True: Exit Function
    If (MemInteger(A) And &H3FFF&) = VT_VARIANT Then A = MemLongLong(A + 8)
    If MemInteger(A) <> VT_ERROR Then Exit Function
    LeftOut = (MemLong(A + 8) = MISSING)
End Function

' Calls the adapter of D with the arguments; Kind: with LK_LET or LK_SET a value comes after them.
Private Sub Run(ByVal P As LongLong, ByVal D As LongLong, ByVal Args As LongLong, ByVal Count As Long, _
    ByVal Names As LongLong, ByVal NameCount As Long, ByVal Kind As Long, ByVal Out As LongLong)
    Dim k As Long
    If NameCount = 0 And Count = MemLongLong(D + LD_PARAMS) And (MemLongLong(D + LD_FLAGS) And LF_PARAMARRAY) = 0 Then
        For k = 0 To Count - 1
            If LeftOut(MemLongLong(Args + 8 * k)) Then Exit For
        Next
        If k >= Count Then ObjInvoke MemLongLong(D), P, Args, Out: Exit Sub
    End If
    PlaceArgs P, D, Args, Count, Names, NameCount, Kind, Out
End Sub

' The same when some are named, left out or for a ParamArray: they are put in the order of the parameters first.
Private Sub PlaceArgs(ByVal P As LongLong, ByVal D As LongLong, ByVal Args As LongLong, ByVal Count As Long, _
    ByVal Names As LongLong, ByVal NameCount As Long, ByVal Kind As Long, ByVal Out As LongLong)
    Dim s As Places, at As LongLong, big As LongLong, n As Long, fixed As Long, k As Long, j As Long, a As LongLong
    Dim need As Long, given As Long, list As LongLong, params As Boolean
    n = MemLongLong(D + LD_PARAMS)
    need = MemLongLong(D + LD_REQUIRED)
    params = (MemLongLong(D + LD_FLAGS) And LF_PARAMARRAY) <> 0
    fixed = n
    If params Then
        fixed = n - 1
        If NameCount > 0 Then RaiseNumber 446
    End If
    given = Count - NameCount
    If given > fixed Then
        If Not params Then RaiseNumber 450
        given = fixed
    End If
    at = VarPtr(s)
    On Error GoTo Failed
    If n > ROOM Then
        big = MemAlloc(8 * CLngLng(n + 1))
        at = big
    End If
    For k = 0 To given - 1
        a = MemLongLong(Args + 8 * k)
        If k < need Then
            MemLongLong(at + 8 * k) = a
        ElseIf Not LeftOut(a) Then
            MemLongLong(at + 8 * k) = a
        End If
    Next
    For j = 0 To NameCount - 1
        For k = 0 To n - 1
            If SameName(MemLongLong(MemLongLong(D + LD_NAMES) + 8 * k), MemLongLong(Names + 8 * j)) Then Exit For
        Next
        If k >= n Then RaiseNumber 448
        If k < given Or MemLongLong(at + 8 * k) <> 0 Then RaiseNumber 448
        MemLongLong(at + 8 * k) = MemLongLong(Args + 8 * (Count - NameCount + j))
    Next
    For k = 0 To need - 1
        If MemLongLong(at + 8 * k) = 0 Then
            If (MemLongLong(D + LD_FLAGS) And LF_OWN) <> 0 Then IndexError 385, Kind
            RaiseNumber IIf((MemLongLong(D + LD_FLAGS) And LF_LIBRARY) <> 0, 450, 449)
        End If
    Next
    If params Then
        list = ListOf(Args + 8 * fixed, Count - fixed)
        MemLongLong(at + 8 * fixed) = VarPtr(list)
    End If
    If (Kind And (LK_LET Or LK_SET)) <> 0 Then MemLongLong(at + 8 * n) = MemLongLong(Args + 8 * Count)
    ObjInvoke MemLongLong(D), P, at, Out
    If list <> 0 Then ArrFree list
    If big <> 0 Then MemFree big
    Exit Sub
Failed:
    If list <> 0 Then ArrFree list
    If big <> 0 Then MemFree big
    RaisePending
End Sub

' The array of a ParamArray with the N arguments at Args (N may be less than 0: none).
Private Function ListOf(ByVal Args As LongLong, ByVal N As Long) As LongLong
    Dim b As Box, d As LongLong, p As LongLong, a As LongLong, k As Long
    If N < 0 Then N = 0
    b.Value = N - 1
    d = ArrNew(1, 24, 5, 0, 0, VarPtr(b))
    p = MemLongLong(d + 48)
    For k = 0 To N - 1
        a = MemLongLong(Args + 8 * k)
        If a = 0 Then
            MemLongLong(p) = VT_ERROR
            MemLongLong(p + 8) = MISSING And &HFFFFFFFF^
        ElseIf IsRef(a) Then
            VarRefOf p, a
        Else
            Take p, a
        End If
        p = p + 24
    Next
    ListOf = d
End Function

' Dst (which holds nothing) takes over the contents of the temporary Src.
Private Sub Take(ByVal Dst As LongLong, ByVal Src As LongLong)
    MemCopy Dst, Src, 24
    MemZero Src, 24
End Sub

' ---------------------------------------------------------------- called by the adapters

' The argument A for a ByVal Variant: Dst (which holds nothing) gets the value.
Public Sub LateTake(ByVal Dst As LongLong, ByVal A As LongLong)
    If IsRef(A) Then VarCopy Dst, A Else Take Dst, A
End Sub

' The argument A for a ByVal parameter of another type: the Variant to convert, borrowed (Room: a place for it). Null has
' no value to give (error 13, as VB6).
Public Function LateView(ByVal A As LongLong, ByVal Room As LongLong) As LongLong
    If IsRef(A) Then A = VarView(A, Room)
    If VtOf(A) = VT_NULL Then RaiseNumber 13
    LateView = A
End Function

' The String of the argument A, which the caller owns from now on.
Public Function LateString(ByVal A As LongLong) As LongLong
    Dim b As Box
    If MemInteger(A) = VT_STRING Then
        LateString = MemLongLong(A + 8)
        MemLongLong(A) = 0
        MemLongLong(A + 8) = 0
    Else
        LateString = VarToStr(LateView(A, VarPtr(b)), 0)
    End If
End Function

' The object of the argument A as one of the class Info, counted (0 for Nothing); error 13 for anything else.
Public Function LateObject(ByVal A As LongLong, ByVal Info As LongLong) As LongLong
    Dim b As Box
    If IsRef(A) Then A = VarView(A, VarPtr(b))
    If VtOf(A) <> VT_OBJECT Then RaiseNumber 13
    LateObject = VarToObject(A, Info)
End Function

' The same for a property of VB6's own objects, for which another object is error Number.
Public Function LateObjectOr(ByVal A As LongLong, ByVal Info As LongLong, ByVal Number As Long) As LongLong
    Dim b As Box
    If VtOf(LateView(A, VarPtr(b))) <> VT_OBJECT Then RaiseNumber 13
    On Error GoTo Failed
    LateObjectOr = LateObject(A, Info)
    Exit Function
Failed:
    If Number = 425 Then ErrSet 425, "", "Invalid object use": RaisePending
    RaiseNumber Number
End Function

' The argument A for a ByRef parameter of the type Vt (type info Info): the address of a variable of just that type, or of
' a value in T, a Variant that holds nothing. A variable of another type is error 13, but a Variant that holds a value of
' that type and an object variable of another class are taken: LateBack brings them what the member left in T.
Public Function LateRef(ByVal A As LongLong, ByVal Vt As Long, ByVal Info As LongLong, ByVal T As LongLong) As LongLong
    Dim w As Long, v As LongLong, b As Box
    If IsRef(A) Then
        w = MemInteger(A) And &H3FFF&
        If w = VT_VARIANT Then
            v = MemLongLong(A + 8)
            If VtOf(v) <> Vt Then RaiseNumber 13
        ElseIf w <> Vt Then
            RaiseNumber 13
        ElseIf MemLongLong(A + 16) = Info Or Not HasInfo(Vt) Then
            LateRef = MemLongLong(A + 8)
            Exit Function
        ElseIf MemLong(A + 4) = LOOSE_ARRAY Then
            LateRef = MemLongLong(A + 8)
            OfClass LateRef, Info
            MemLongLong(A + 16) = Info
            Exit Function
        ElseIf Vt = VT_OBJECT Then
            v = VarView(A, VarPtr(b))
        Else
            RaiseNumber 13
        End If
        If Vt <> VT_OBJECT And HasInfo(Vt) Then
            If MemLongLong(v + 16) <> Info Then RaiseNumber 13
        End If
        If Vt = VT_OBJECT Then
            MemLongLong(T + 8) = LateObject(v, Info)
            MemLongLong(T) = VT_OBJECT
        Else
            VarCopy T, v
        End If
    Else
        If VtOf(A) = VT_NULL Then RaiseNumber 13
        If Vt = VT_OBJECT Then
            MemLongLong(T + 8) = LateObject(A, Info)
            MemLongLong(T) = VT_OBJECT
        ElseIf VtOf(A) = Vt Then
            If HasInfo(Vt) And MemLongLong(A + 16) <> Info Then
                If MemLong(A + 4) <> LOOSE_ARRAY Then RaiseNumber 13
                OfClass A + 8, Info
                MemLongLong(A + 16) = Info
            End If
            Take T, A
        ElseIf Vt >= VT_RECORD And Vt <> 128 Then
            RaiseNumber 13
        ElseIf Vt = VT_DECIMAL Then
            VarPut T, Vt, 0, A
            LateRef = T
            Exit Function
        Else
            VarPut T + 8, Vt, 0, A
            MemLongLong(T) = Vt
        End If
    End If
    LateRef = T + 8
    If Vt = VT_RECORD Then LateRef = MemLongLong(T + 8)
    ' a Decimal's own 16 bytes have 0 where a Variant has its type
    If Vt = VT_DECIMAL Then MemInteger(T) = 0: LateRef = T
End Function

' The array of objects whose descriptor is at At gets elements of the class Info; error 13 when one is of another.
Private Sub OfClass(ByVal At As LongLong, ByVal Info As LongLong)
    Dim d As LongLong
    d = MemLongLong(At)
    If d = 0 Then Exit Sub
    MemLongLong(At) = CastObjects(d, Info)
    ArrFree d
End Sub

' Values of the type Vt have a type info: objects, Types and arrays of them.
Private Function HasInfo(ByVal Vt As Long) As Boolean
    If Vt >= VT_ARRAY Then Vt = Vt - VT_ARRAY
    HasInfo = (Vt = VT_OBJECT Or Vt = VT_RECORD)
End Function

' After the call: see LateRef.
Public Sub LateBack(ByVal A As LongLong, ByVal Vt As Long, ByVal Info As LongLong, ByVal T As LongLong)
    If A = 0 Then Exit Sub                      ' left out
    If Not IsRef(A) Then Exit Sub
    If (MemInteger(A) And &H3FFF&) = VT_VARIANT Then
        If Vt = VT_DECIMAL Then MemInteger(T) = VT_DECIMAL
        VarMove MemLongLong(A + 8), T
    ElseIf Vt = VT_OBJECT Then
        If MemLongLong(A + 16) <> Info Then VarPutObject MemLongLong(A + 8), VT_OBJECT, MemLongLong(A + 16), T
    End If
End Sub

' An object variable At (of the class Info) was given to a ByRef parameter of another class: the object that the callee
' left at From goes back into it (error 13 when it does not fit).
Public Sub ObjBack(ByVal At As LongLong, ByVal Info As LongLong, ByVal From As LongLong)
    Dim t As Box
    t.Word = VT_OBJECT
    t.Value = MemLongLong(From)
    MemLongLong(From) = 0
    ' (it is the UserControl inside what was given)
    If t.Value <> 0 And MemLongLong(At) <> 0 Then If t.Value = InsideOf(MemLongLong(At)) Then ObjRelease t.Value: Exit Sub
    On Error GoTo Failed
    VarPutObject At, VT_OBJECT, Info, VarPtr(t)
    Exit Sub
Failed:
    VarFree VarPtr(t)
    RaisePending
End Sub

Private Function InsideOf(ByVal Obj As LongLong) As LongLong
    If Not ObjForeign(Obj) Then InsideOf = ObjInside(StartOf(Obj))
    If ProjectCarried Then InsideDone                ' (it is only compared)
End Function

' ---------------------------------------------------------------- v(1) of a Variant: an array or an object

' The indices of an array: N LongLongs from the arguments Args.
Public Sub ReadIndexes(ByVal Args As LongLong, ByVal N As Long, ByVal Dst As LongLong)
    Dim k As Long, a As LongLong, b As Box
    If N > ROOM Then RaiseNumber 9
    For k = 0 To N - 1
        a = MemLongLong(Args + 8 * k)
        If LeftOut(a) Then RaiseNumber 9
        If IsRef(a) Then a = VarView(a, VarPtr(b))
        MemLongLong(Dst + 8 * k) = VarToWhole(a, 64, 0)
    Next
End Sub

' Out (which holds nothing) becomes a copy of the element Args of the array in V.
Private Sub ReadElement(ByVal V As LongLong, ByVal Args As LongLong, ByVal N As Long, ByVal Out As LongLong)
    Dim s As Places, b As Box
    ReadIndexes Args, N, VarPtr(s)
    VarCopy Out, VarElem(V, N, VarPtr(s), VarPtr(b), 0, 0)
End Sub

' V(indices) with an object in V: its default member. The N indices at Idx are LongLongs, a byte of Kinds for each tells
' the type it has in the program. Value: of a Let or Set, else 0.
Public Sub IndexObject(ByVal V As LongLong, ByVal N As LongLong, ByVal Idx As LongLong, ByVal Kinds As LongLong, ByVal Kind As Long, _
    ByVal Value As LongLong, ByVal Out As LongLong)
    Dim b As Boxes, a As Places, k As Long
    For k = 0 To N - 1
        b.B(k).Word = Kinds And 255
        b.B(k).Value = MemLongLong(Idx + 8 * k)
        a.A(k) = VarPtr(b) + 24 * k
        Kinds = Kinds \ 256
    Next
    a.A(k) = Value
    HoldDefault MemLongLong(V + 8), Kind, VarPtr(a), N, Out
End Sub

' UseDefault with the object held while its member runs.
Private Sub HoldDefault(ByVal Obj As LongLong, ByVal Kind As Long, ByVal Args As LongLong, ByVal Count As Long, ByVal Out As LongLong)
    If Obj = 0 Then RaiseNumber 91
    ObjAddRef Obj
    On Error GoTo Failed
    UseDefault Obj, Kind, Args, Count, 0, 0, Out, 0
    ObjRelease Obj
    Exit Sub
Failed:
    ObjRelease Obj
    RaisePending
End Sub

' V(arguments) as VarElem, for indices that may be of any type.
Public Function VarElemAny(ByVal V As LongLong, ByVal N As LongLong, ByVal Args As LongLong, ByVal Out As LongLong, ByVal Hold As LongLong) As LongLong
    Dim s As Places
    If VtOf(V) = VT_OBJECT Then
        VarFree Hold
        HoldDefault MemLongLong(V + 8), LK_READ, Args, N, Hold
        VarElemAny = Hold
    Else
        ReadIndexes Args, N, VarPtr(s)
        VarElemAny = VarElem(V, N, VarPtr(s), Out, 0, 0)
    End If
End Function

' The same for a ByRef Variant parameter (VarElemRef).
Public Function VarElemRefAny(ByVal V As LongLong, ByVal N As LongLong, ByVal Args As LongLong, ByVal Out As LongLong, ByVal Hold As LongLong) As LongLong
    Dim s As Places
    If VtOf(V) = VT_OBJECT Then
        VarElemRefAny = VarElemAny(V, N, Args, Out, Hold)
    Else
        ReadIndexes Args, N, VarPtr(s)
        VarElemRefAny = VarElemRef(V, N, VarPtr(s), Out, 0, 0)
    End If
End Function

' V(arguments) = Src, or Set (Kind LK_SET). Args has room for the value after the N arguments.
Public Sub VarElemPutAny(ByVal V As LongLong, ByVal N As LongLong, ByVal Args As LongLong, ByVal Src As LongLong, ByVal Kind As Long)
    Dim s As Places, t As Box
    If VtOf(V) = VT_OBJECT Then
        MemLongLong(Args + 8 * N) = Src
        HoldDefault MemLongLong(V + 8), Kind, Args, N, VarPtr(t)
        VarFree VarPtr(t)
    Else
        ReadIndexes Args, N, VarPtr(s)
        If Kind = LK_SET Then VarElemSet V, N, VarPtr(s), Src, 0 Else VarElemLet V, N, VarPtr(s), Src, 0
    End If
End Sub

' The array that V holds, which the caller locks for the rest of a statement; 0 when it holds none.
Public Function VarLock(ByVal V As LongLong) As LongLong
    If VtOf(V) < VT_ARRAY Then Exit Function
    VarLock = MemLongLong(V + 8)
End Function

' V is what a call gave: an array in it is a copy, which no store may change (error 451).
Public Sub VarNotCopy(ByVal V As LongLong)
    If VtOf(V) >= VT_ARRAY Then RaiseNumber 451
End Sub

' ---------------------------------------------------------------- For Each

' The enumerator of the object Obj: what its member with VB_UserMemId = -4 gives. Nothing: error 91; no such member: 438;
' something else than an enumerator: 451.
Public Function EachOver(ByVal Obj As LongLong) As CollectionEnum
    Dim p As LongLong, r As LongLong, v As Variant
    If Obj = 0 Then RaiseNumber 91
    If ObjForeign(Obj) Then
        Set EachOver = New CollectionEnum
        EachOver.AttachForeign SysComEach(Obj)
        Exit Function
    End If
    p = StartOf(Obj)
    r = MemLongLong(TableOf(p) + LT_ENUM)
    If r = 0 Then
        p = ObjInside(p)
        If p <> 0 Then r = MemLongLong(TableOf(p) + LT_ENUM)
        If ProjectCarried Then If r = 0 Then InsideDone
        If r = 0 Then
            Set EachOver = New CollectionEnum
            If ProjectCarried Then EachOver.AttachForeign EachControl(ControlOf(StartOf(Obj))) Else EachOver.AttachForeign SysComEach(ControlOf(StartOf(Obj)))
            Exit Function
        End If
    End If
    If ProjectCarried Then InvokeInside p, r, LK_READ, 0, 0, 0, 0, VarPtr(v), 0 Else Invoke p, r, LK_READ, 0, 0, 0, 0, VarPtr(v), 0
    If Not IsObject(v) Then RaiseNumber 451
    p = MemLongLong(VarPtr(v) + 8)
    If p = 0 Then RaiseNumber 91
    If ObjForeign(p) Then
        ' the program's class hands on the enumerator of an object of another program
        Set EachOver = New CollectionEnum
        EachOver.AttachForeign SysComEnum(p)
        Exit Function
    End If
    If Not TypeOf v Is CollectionEnum Then RaiseNumber 451
    Set EachOver = v
End Function

' The object a For Each goes over, borrowed, or 0 when V holds none (then it must be an array).
Public Function VarEachObject(ByVal V As LongLong) As LongLong
    If VtOf(V) <> VT_OBJECT Then Exit Function
    VarEachObject = MemLongLong(V + 8)
    If VarEachObject = 0 Then RaiseNumber 91
End Function

' The procedure with the record R (CodeGen.WriteDebugModule), a member of the object at P or of a standard module (0); the arguments as LateByName's.
Public Sub LateProc(ByVal P As LongLong, ByVal R As LongLong, ByVal Kind As Long, ByVal Args As LongLong, ByVal N As Long, ByVal Out As LongLong)
    Dim s As Places, k As Long
    If N > ROOM Then RaiseNumber 450
    For k = 0 To N - 1
        s.A(k) = Args + 24 * k
    Next
    If P <> 0 Then P = StartOf(P)
    If Kind = LK_LET Or Kind = LK_SET Then N = N - 1
    Invoke P, R, Kind, VarPtr(s), N, 0, 0, Out, 0
End Sub

' ---------------------------------------------------------------- CallByName

' Name in lower case, and Written as the program gives it; Args: the N arguments (Variants or references, 24 bytes each) one after the other.
' CallByName in a project with copies of the library's procedures: a member that has one is found by its name with the mark (CodeGen.WriteLateTable).
Public Function CallCopyByName(ByVal Object As Object, ByVal ProcName As String, ByVal CallType As VbCallType, ParamArray Args() As Variant) As Variant
    Dim n As Long, p As LongLong
    n = UBound(Args) + 1
    If n > 0 Then p = VarPtr(Args(0))
    LateOrCopy ObjPtr(Object), LCase$(ProcName), ProcName, CallType, p, n, VarPtr(CallCopyByName)
End Function

' The same for the Immediate window. Low: the name in lower case.
Public Sub LateOrCopy(ByVal Obj As LongLong, ByVal Low As String, ByVal Written As String, ByVal Kind As Long, ByVal Args As LongLong, ByVal N As Long, ByVal Out As LongLong)
    If InStr(ProjectCopiedNames, "|" & Low & "|") > 0 Then Low = Low & "~"
    LateByName Obj, StrPtr(Low), StrPtr(Written), Kind, Args, N, Out
End Sub

#If DebugBuild Then
' The member Low (lower case) of the object at Obj is a property of a class of the library's that needs no argument: to read it runs none of the program's code.
Public Function LateIsPlain(ByVal Obj As LongLong, ByVal Low As String) As Boolean
    Dim p As LongLong, r As LongLong, g As LongLong
    If Obj = 0 Then Exit Function
    If ObjForeign(Obj) Then Exit Function
    If InStr(ProjectCopiedNames, "|" & Low & "|") > 0 Then Exit Function
    p = StartOf(Obj)
    r = Find(p, StrPtr(Low), HashOf(StrPtr(Low)))
    If r <> 0 Then
        g = MemLongLong(r + LR_GET)
        ' (Collection.Count is a method)
        If g = 0 And Low = "count" Then g = MemLongLong(r + LR_METHOD)
        If g <> 0 Then LateIsPlain = (MemLongLong(g + LD_FLAGS) And LF_LIBRARY) <> 0 And MemLongLong(g + LD_REQUIRED) = 0
    End If
    If ProjectCarried Then InsideDone
End Function
#End If

Public Sub LateByName(ByVal Obj As LongLong, ByVal Name As LongLong, ByVal Written As LongLong, ByVal Kind As Long, ByVal Args As LongLong, ByVal N As Long, _
    ByVal Out As LongLong)
    Dim s As Places, at As LongLong, big As LongLong, p As LongLong, r As LongLong, k As Long, t As Box
    If Obj = 0 Then RaiseNumber 5
    If Not ObjForeign(Obj) Then
        p = StartOf(Obj)
        r = Find(p, Name, HashOf(Name))
        If r = 0 Then
            Obj = ControlOf(StartOf(Obj))
            p = 0
            If ProjectCarried Then r = -1                                   ' (to be given back)
        End If
    End If
    If ProjectCarried Then
        ' (the value of a Let may have such an object in it too, so this one is held here)
        If Kind <> LK_METHOD And Kind <> LK_GET And Kind <> LK_READ And Kind <> LK_LET And Kind <> LK_SET Then InsideDone: RaiseNumber 438
        If p <> 0 Then ObjAddRef p
        InsideDone
    End If
    If Kind <> LK_METHOD And Kind <> LK_GET And Kind <> LK_READ And Kind <> LK_LET And Kind <> LK_SET Then RaiseNumber 438
    at = VarPtr(s)
    On Error GoTo Failed
    If N > ROOM Then
        big = MemAlloc(8 * CLngLng(N))
        at = big
    End If
    For k = 0 To N - 1
        MemLongLong(at + 8 * k) = Args + 24 * k
    Next
    If Kind = LK_LET Or Kind = LK_SET Then
        ' the last argument is the value
        If N = 0 Then RaiseNumber 449
        N = N - 1
        VarCopy VarPtr(t), Args + 24 * N
        MemLongLong(at + 8 * N) = VarPtr(t)
    End If
    If ProjectCarried Then
        If r = -1 Then
            CallControl Obj, Written, Kind Or LK_BYNAME, at, N, 0, 0, Out
            VarFree VarPtr(t)
            If big <> 0 Then MemFree big
            Exit Sub
        End If
    End If
    If p = 0 Then
        SysComCall Obj, Written, Kind Or LK_BYNAME, at, N, 0, 0, Out
    Else
        InvokeInside p, r, Kind Or LK_BYNAME, at, N, 0, 0, Out, 0
    End If
    VarFree VarPtr(t)
    If big <> 0 Then MemFree big
    If ProjectCarried Then If p <> 0 Then ObjRelease p
    Exit Sub
Failed:
    If ProjectCarried Then If p <> 0 Then ObjRelease p
    VarFree VarPtr(t)
    If big <> 0 Then MemFree big
    RaisePending
End Sub

' Dst (which holds nothing) gets the value of A for a Let: of an object the value of its default member.
Public Sub LateReadValue(ByVal Dst As LongLong, ByVal A As LongLong)
    Dim b As Box
    If IsRef(A) Then A = VarView(A, VarPtr(b))
    VarLet Dst, A
End Sub

' ---------------------------------------------------------------- called from outside the program (SysCom)
' There the members of the object at P have numbers: their places in the table + 1; 0 is the default member, -4 the enumerator.

' The number of the member Name (in lower case), or -1.
Public Function LateId(ByVal P As LongLong, ByVal Name As String) As Long
    If Name = "" Then Exit Function
    LateId = Position(TableOf(StartOf(P)), StrPtr(Name), HashOf(StrPtr(Name))) + 1
    If LateId = 0 Then LateId = -1
End Function

' The member with the number Id, or 0.
Private Function MemberAt(ByVal Start As LongLong, ByVal Id As Long) As LongLong
    Dim t As LongLong
    t = TableOf(Start)
    If Id = 0 Then
        MemberAt = MemLongLong(t + LT_DEFAULT)
    ElseIf Id = -4 Then
        MemberAt = MemLongLong(t + LT_ENUM)
    ElseIf Id > 0 And Id <= MemLongLong(t + LT_COUNT) Then
        MemberAt = MemLongLong(t + LT_FIRST + 8 * (CLngLng(Id) - 1))
    End If
End Function

' The place (from 0) of the parameter Name (in lower case) of the member Id, or -1.
Public Function LateParamId(ByVal P As LongLong, ByVal Id As Long, ByVal Name As String) As Long
    Dim r As LongLong, d As LongLong, use As Long, k As LongLong
    LateParamId = -1
    r = MemberAt(StartOf(P), Id)
    If r = 0 Then Exit Function
    For use = LR_METHOD To LR_SET Step 8
        d = MemLongLong(r + use)
        If d <> 0 Then
            For k = 0 To MemLongLong(d + LD_PARAMS) - 1
                If SameName(MemLongLong(MemLongLong(d + LD_NAMES) + 8 * k), StrPtr(Name)) Then LateParamId = k: Exit Function
            Next
        End If
    Next
End Function

' The member Id of the object at P with Count arguments (as Invoke). False: there is none.
Public Function LateServe(ByVal P As LongLong, ByVal Id As Long, ByVal Kind As Long, ByVal Args As LongLong, ByVal Count As Long, _
    ByVal Out As LongLong) As Boolean
    Dim r As LongLong
    r = MemberAt(StartOf(P), Id)
    If r = 0 Then Exit Function
    Invoke StartOf(P), r, Kind, Args, Count, 0, 0, Out, 0
    LateServe = True
End Function

' The handler with the record R (CodeGen.HandlerRecord) of the object at P.
Public Sub LateHandle(ByVal P As LongLong, ByVal R As LongLong, ByVal Args As LongLong, ByVal Count As Long)
    Dim out(0 To 2) As LongLong
    Invoke P, R, LK_METHOD, Args, Count, 0, 0, VarPtr(out(0)), 0
End Sub

' The object at P is the enumerator of a Collection.
Public Function LateIsEnum(ByVal P As LongLong) As Boolean
    Dim o As Object
    MemLongLong(VarPtr(o)) = StartOf(P)            ' borrowed
    LateIsEnum = TypeOf o Is CollectionEnum
    MemLongLong(VarPtr(o)) = 0
End Function

' Its next item, into Out (which holds nothing): False when there is none.
Public Function LateEnumNext(ByVal P As LongLong, ByVal Out As LongLong) As Boolean
    Dim e As CollectionEnum, at As LongLong
    MemLongLong(VarPtr(e)) = StartOf(P)
    at = EachPlace(e)
    MemLongLong(VarPtr(e)) = 0
    LateEnumNext = (EachNext(at, Out) <> 0)
End Function

' A new object of the program's class Name (in lower case; before the name "@" for a UserControl, "%" for a property page) into the object
' variable at Out; False when there is no such class.
' ProjectClasses: how many, then for each its name and the procedure that makes one (CodeGen.WriteClassNames).
Public Function ObjFromProgram(ByVal Name As String, ByVal Out As LongLong) As Boolean
    Dim p As LongLong, k As LongLong, nm As String
    ' (one that is made on another thread: SysCom.SysComCreate)
    If ServeOwn <> 0 Then If ComCall(ServeOwn, -1, MemLongLong(VarPtr(Name)), 0) = 0 Then Exit Function
    p = ProjectClasses
    For k = 1 To MemLongLong(p)
        nm = StrTake(StrCopy(MemLongLong(p + 16 * k - 8)))
        If nm = Name Then
            ObjDefault MemLongLong(p + 16 * k), Out, 0
            ObjFromProgram = True
            Exit Function
        End If
    Next
End Function
