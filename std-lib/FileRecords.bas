Attribute VB_Name = "FileRecords"
' Get and Put (vb6-lang/13-files.md "Records"): the bytes are VB6's. The compiler gives a reference to the variable: a Variant with
' the word VT_BYREF + the variable's, its address at +8 (an array variable's slot) and at +16: of a String * n the length n, of a
' Type its file layout (FL_...), of an array what its elements have. A value (Put) is in a temporary.
'
' The file is locked from FileEnter to FileDone. No code of the program may run in between, so what a Get replaces that may hold
' objects (Variants, arrays) goes to a list that is freed at the end (Later). Errors come to FilesGet and FilesPut.
Option Explicit

Private Const VT_STRING As Long = 8
Private Const VT_OBJECT As Long = 9
Private Const VT_ERROR As Long = 10
Private Const VT_BOOLEAN As Long = 11
Private Const VT_VARIANT As Long = 12
Private Const VT_DECIMAL As Long = 14
Private Const VT_BYTE As Long = 17
Private Const VT_LONGLONG As Long = 20
Private Const VT_RECORD As Long = 36
Private Const VT_LONG128 As Long = 128
Private Const VT_ARRAY As Long = 8192

Private Const AD_DIMS As Long = 0            ' an array's descriptor (Runtime, "arrays")
Private Const AD_FLAGS As Long = 8
Private Const AD_LOCKS As Long = 16
Private Const AD_ESIZE As Long = 24
Private Const AD_EKIND As Long = 32
Private Const AD_DATA As Long = 48
Private Const AD_BOUNDS As Long = 56

Private Const FL_SIZE As Long = 0            ' a Type's file layout: its size in memory
Private Const FL_COUNT As Long = 8           ' the number of members
Private Const FL_INFO As Long = 16           ' its type info
Private Const FL_HOLDS As Long = 24          ' the kind of its elements in an array: 3 when it holds something to free, else 0
Private Const FL_BYTES As Long = 32          ' the bytes its plain members have in a file
Private Const FL_FIRST As Long = 40
Private Const FM_BYTES As Long = 40          ' for each member: offset, word, count (a fixed array's), stride, what +16 is above

Private Const BIG_PIECE As LongLong = 65536  ' plain elements of this size are written straight from the array

' The bytes of a Put.
Private Type Growing
    At As LongLong
    Used As LongLong
    Room As LongLong
    Written As LongLong                      ' how many are in the file already
    File As LongLong
End Type

' What a Get took from the variables: a list of blocks with the next one's address and a Variant.
Private Type Waste
    First As LongLong
End Type

Private Function PlainSize(ByVal T As Long) As LongLong
    Select Case T
    Case 2, VT_BOOLEAN: PlainSize = 2
    Case 3, 4: PlainSize = 4
    Case 5, 6, 7, VT_LONGLONG: PlainSize = 8
    Case VT_DECIMAL, VT_LONG128: PlainSize = 16
    Case VT_BYTE: PlainSize = 1
    End Select
End Function

' ---------------------------------------------------------------- Put

' Put #Number, Record (when Given), what Ref refers to.
Public Sub FilesPut(ByVal Number As Long, ByVal Record As LongLong, ByVal Given As Long, ByVal Ref As LongLong)
    Dim g As Growing, f As LongLong, t As Long, e As Long
    f = FileEnter(Number, 36)
    g.File = f
    On Error GoTo Failed
    RecordStart f, Record, Given, False, 0
    t = MemInteger(Ref) And &H3FFF&
    PutAny g, t, MemLongLong(Ref + 8), MemLongLong(Ref + 16), RecordIsRandom(f)
    RecordWrite f, g.Written, g.At, g.Used
    RecordWritten f, g.Written + g.Used
    FileLeave f
    SysFree g.At
    Exit Sub
Failed:
    e = ErrNumber()
    SysFree g.At
    FileDone f, e
End Sub

' Room for Bytes more bytes; gives where they go.
Private Function Room(ByRef G As Growing, ByVal Bytes As LongLong) As LongLong
    Dim n As LongLong, p As LongLong
    If Not RecordFits(G.File, G.Written + G.Used + Bytes) Then RaiseNumber 59
    If G.Used + Bytes > G.Room Then
        n = G.Room * 2
        If n < G.Used + Bytes Then n = G.Used + Bytes
        If n < 256 Then n = 256
        p = SysAlloc(n)
        If p = 0 Then RaiseNumber 7
        If G.Used > 0 Then MemCopy p, G.At, G.Used
        SysFree G.At
        G.At = p
        G.Room = n
    End If
    Room = G.At + G.Used
    G.Used = G.Used + Bytes
End Function

Private Sub PutBytes(ByRef G As Growing, ByVal P As LongLong, ByVal Bytes As LongLong)
    Dim q As LongLong
    If Bytes <= 0 Then Exit Sub
    If Bytes >= BIG_PIECE Then
        If Not RecordFits(G.File, G.Written + G.Used + Bytes) Then RaiseNumber 59
        RecordWrite G.File, G.Written, G.At, G.Used
        G.Written = G.Written + G.Used
        G.Used = 0
        RecordWrite G.File, G.Written, P, Bytes
        G.Written = G.Written + Bytes
        Exit Sub
    End If
    q = Room(G, Bytes)
    MemCopy q, P, Bytes
End Sub

Private Sub PutWord(ByRef G As Growing, ByVal W As Long)
    Dim q As LongLong
    q = Room(G, 2)
    MemByte(q) = W And 255
    MemByte(q + 1) = (W \ 256) And 255
End Sub

' The value of type word T at P. Counted: a String has its length before it, and a dynamic array its bounds.
Private Sub PutAny(ByRef G As Growing, ByVal T As Long, ByVal P As LongLong, ByVal Info As LongLong, ByVal Counted As Boolean)
    Dim d As LongLong
    If T = VT_STRING Then
        If Info <> 0 Then PutText G, P, Info, False Else PutText G, MemLongLong(P), StrLenB(MemLongLong(P)) \ 2, Counted
    ElseIf T = VT_VARIANT Then
        PutVariant G, P
    ElseIf T = VT_RECORD Then
        PutRecord G, P, Info
    ElseIf T >= VT_ARRAY Then
        d = MemLongLong(P)
        If Not Counted Then
            If d <> 0 Then PutElements G, T - VT_ARRAY, d, Info
        ElseIf d = 0 Then
            PutWord G, 0
        Else
            If (MemLongLong(d + AD_FLAGS) And 1) = 0 Then PutBounds G, d
            PutElements G, T - VT_ARRAY, d, Info
        End If
    ElseIf T = VT_OBJECT Then
        RaiseNumber 13
    Else
        PutBytes G, P, PlainSize(T)
    End If
End Sub

' Units characters at P in the ANSI code page.
Private Sub PutText(ByRef G As Growing, ByVal P As LongLong, ByVal Units As LongLong, ByVal Counted As Boolean)
    Dim i As LongLong, n As LongLong, q As LongLong
    ' most texts are ASCII
    For i = 0 To Units - 1
        If (MemInteger(P + i * 2) And &HFF80&) <> 0 Then Exit For
    Next
    If i >= Units Then n = Units Else n = SysAnsiEncode(P, Units, 0, 0)
    If Counted Then
        If n < 65535 Then
            PutWord G, n
        Else
            PutWord G, 65535
            q = Room(G, 4)
            If n < 4294967295^ Then
                MemCopy q, VarPtr(n), 4
            Else
                MemLong(q) = -1
                q = Room(G, 8)
                MemCopy q, VarPtr(n), 8
            End If
        End If
    End If
    If n = 0 Then Exit Sub
    q = Room(G, n)
    If i >= Units Then
        For i = 0 To Units - 1
            MemByte(q + i) = MemInteger(P + i * 2)
        Next
    Else
        n = SysAnsiEncode(P, Units, q, n)
    End If
End Sub

' A Variant: its type word, then the value.
Private Sub PutVariant(ByRef G As Growing, ByVal V As LongLong)
    Dim t As Long, d As LongLong
    t = MemInteger(V) And &H7FFF&
    If t = VT_OBJECT Or t = VT_RECORD Or t = VT_ARRAY + VT_OBJECT Or t = VT_ARRAY + VT_RECORD Then RaiseNumber 13
    PutWord G, t
    Select Case t
    Case 0, 1
    Case VT_STRING: PutText G, MemLongLong(V + 8), StrLenB(MemLongLong(V + 8)) \ 2, True
    Case VT_ERROR: PutBytes G, V + 8, 4
    Case VT_DECIMAL: PutBytes G, V, 16
    Case Is >= VT_ARRAY
        d = MemLongLong(V + 8)
        If d = 0 Then
            PutWord G, 0
        Else
            PutBounds G, d
            PutElements G, t - VT_ARRAY, d, 0
        End If
    Case Else: PutBytes G, V + 8, PlainSize(t)
    End Select
End Sub

' The number of dimensions, then of each, the last first, how many elements and the lower bound. Those that no 32 bits hold: 8
' bytes for each, and the number of dimensions has the bit &H8000.
Private Sub PutBounds(ByRef G As Growing, ByVal D As LongLong)
    Dim k As LongLong, n As LongLong, big As Boolean, b As LongLong, q As LongLong
    n = MemLongLong(D + AD_DIMS)
    For k = 0 To n - 1
        b = D + AD_BOUNDS + 16 * k
        If MemLongLong(b) > 2147483647 Then big = True
        If MemLongLong(b + 8) > 2147483647 Or MemLongLong(b + 8) < -2147483648^ Then big = True
    Next
    If big Then PutWord G, n + 32768 Else PutWord G, n
    For k = n - 1 To 0 Step -1
        b = D + AD_BOUNDS + 16 * k
        If big Then
            q = Room(G, 16)
            MemCopy q, b, 16
        Else
            q = Room(G, 8)
            MemCopy q, b, 4
            MemCopy q + 4, b + 8, 4
        End If
    Next
End Sub

Private Sub PutElements(ByRef G As Growing, ByVal T As Long, ByVal D As LongLong, ByVal Info As LongLong)
    If T = VT_STRING Then
        If MemLongLong(D + AD_EKIND) = 0 Then Info = MemLongLong(D + AD_ESIZE) \ 2 Else Info = 0
    End If
    PutRun G, T, MemLongLong(D + AD_DATA), ArrTotal(D), MemLongLong(D + AD_ESIZE), Info
End Sub

' Count values of type word T, Stride bytes apart.
Private Sub PutRun(ByRef G As Growing, ByVal T As Long, ByVal P As LongLong, ByVal Count As LongLong, ByVal Stride As LongLong, ByVal Info As LongLong)
    Dim k As LongLong
    If PlainSize(T) = Stride Then PutBytes G, P, Count * Stride: Exit Sub
    For k = 0 To Count - 1
        PutAny G, T, P + k * Stride, Info, True
    Next
End Sub

Private Sub PutRecord(ByRef G As Growing, ByVal P As LongLong, ByVal Layout As LongLong)
    Dim k As LongLong, m As LongLong
    m = Layout + FL_FIRST
    For k = 1 To MemLongLong(Layout + FL_COUNT)
        PutRun G, MemLongLong(m + 8), P + MemLongLong(m), MemLongLong(m + 16), MemLongLong(m + 24), MemLongLong(m + 32)
        m = m + FM_BYTES
    Next
End Sub

' ---------------------------------------------------------------- Get

' Get #Number, Record (when Given), into what Ref refers to.
Public Sub FilesGet(ByVal Number As Long, ByVal Record As LongLong, ByVal Given As Long, ByVal Ref As LongLong)
    Dim w As Waste, f As LongLong, t As Long, e As Long, ahead As LongLong
    f = FileEnter(Number, 36)
    On Error GoTo Failed
    t = MemInteger(Ref) And &H3FFF&
    ' how much is read from a Binary file at first: no more than what is certainly there
    ahead = 512
    If t = VT_STRING Or t >= VT_ARRAY Then
        ahead = 1
        If t >= VT_ARRAY Then
            If PlainSize(t - VT_ARRAY) = 0 Then ahead = 0
        End If
    ElseIf t = VT_RECORD Then
        ahead = MemLongLong(MemLongLong(Ref + 16) + FL_BYTES)
    ElseIf t <> VT_VARIANT Then
        ahead = PlainSize(t)
    End If
    RecordStart f, Record, Given, True, ahead
    GetAny f, w, t, MemLongLong(Ref + 8), MemLongLong(Ref + 16), RecordIsRandom(f)
    RecordTaken f
    On Error GoTo 0
    FileLeave f
    WasteFree w
    Exit Sub
Failed:
    e = ErrNumber()
    RecordTaken f
    FileLeave f
    On Error GoTo 0
    WasteFree w
    RaiseNumber e
End Sub

' V (a Variant's 24 bytes at P) is freed after the file is free again; P is Empty then.
Private Sub Later(ByRef W As Waste, ByVal P As LongLong)
    Dim q As LongLong
    q = MemAlloc(32)
    MemLongLong(q) = W.First
    MemCopy q + 8, P, 24
    W.First = q
    MemZero P, 24
End Sub

' The same for the array D.
Private Sub LaterArray(ByRef W As Waste, ByVal T As Long, ByVal D As LongLong)
    Dim q As LongLong
    If D = 0 Then Exit Sub
    q = MemAlloc(32)
    MemLongLong(q) = W.First
    MemLongLong(q + 8) = T
    MemLongLong(q + 16) = D
    W.First = q
End Sub

Private Sub WasteFree(ByRef W As Waste)
    Dim q As LongLong
    Do While W.First <> 0
        q = W.First
        W.First = MemLongLong(q)
        VarFree q + 8
        MemFree q
    Loop
End Sub

Private Function TakeWord(ByVal F As LongLong) As Long
    Dim b(0 To 1) As Byte
    RecordTake F, VarPtr(b(0)), 2
    TakeWord = b(0) + b(1) * 256&
End Function

Private Sub GetAny(ByVal F As LongLong, ByRef W As Waste, ByVal T As Long, ByVal P As LongLong, ByVal Info As LongLong, ByVal Counted As Boolean)
    Dim d As LongLong, n As LongLong, s As LongLong
    If T = VT_STRING Then
        If Info <> 0 Then
            TakeChars F, P, Info
        Else
            If Counted Then
                s = TakeText(F)
            Else
                ' as many characters as the variable has
                n = StrLenB(MemLongLong(P)) \ 2
                s = StrAlloc(n * 2)
                On Error GoTo Failed
                TakeChars F, s, n
                On Error GoTo 0
            End If
            d = MemLongLong(P)
            MemLongLong(P) = s
            StrFree d
        End If
    ElseIf T = VT_VARIANT Then
        GetVariant F, W, P
    ElseIf T = VT_RECORD Then
        GetRecord F, W, P, Info
    ElseIf T >= VT_ARRAY Then
        d = MemLongLong(P)
        If Counted Then
            If d <> 0 Then
                If (MemLongLong(d + AD_FLAGS) And 1) <> 0 Then GetElements F, W, T - VT_ARRAY, d, Info: Exit Sub
                If MemLongLong(d + AD_LOCKS) <> 0 Then RaiseNumber 10
            End If
            s = TakeArray(F, W, T - VT_ARRAY, Info)
            MemLongLong(P) = s
            LaterArray W, T, d
        ElseIf d <> 0 Then
            GetElements F, W, T - VT_ARRAY, d, Info
        End If
    ElseIf T = VT_OBJECT Then
        RaiseNumber 13
    Else
        RecordTake F, P, PlainSize(T)
        PlainFix T, P, 1
    End If
    Exit Sub
Failed:
    StrFree s
    RaisePending
End Sub

' The Count values at P came from a file: a Boolean is True or False, a Decimal has no type word.
Private Sub PlainFix(ByVal T As Long, ByVal P As LongLong, ByVal Count As LongLong)
    Dim k As LongLong
    If T = VT_BOOLEAN Then
        For k = 0 To Count - 1
            If MemInteger(P + k * 2) <> 0 Then MemInteger(P + k * 2) = -1
        Next
    ElseIf T = VT_DECIMAL Then
        For k = 0 To Count - 1
            MemInteger(P + k * 16) = 0
            ' (more than 28 decimals there are not)
            If MemByte(P + k * 16 + 2) > 28 Then RaiseNumber 13
            MemByte(P + k * 16 + 3) = MemByte(P + k * 16 + 3) And 128
        Next
    End If
End Sub

' Units characters from the ANSI code page to P: one from every byte, or from two that belong together.
Private Sub TakeChars(ByVal F As LongLong, ByVal P As LongLong, ByVal Units As LongLong)
    Dim b(0 To 511) As Byte, i As LongLong, n As LongLong, k As LongLong, c As Long, first As Long, second As Byte
    first = -1
    Do While i < Units
        n = Units - i
        If n > 512 Then n = 512
        RecordTake F, VarPtr(b(0)), n
        For k = 0 To n - 1
            If first >= 0 Then
                c = SysAnsiPair(first, b(k))
                first = -1
                If c = 0 Then c = 63
            Else
                c = AnsiChar(b(k))
                If c = -1 Then first = b(k)
            End If
            If first < 0 Then
                If c > 32767 Then c = c - 65536
                MemInteger(P + i * 2) = c
                i = i + 1
            End If
        Next
    Loop
End Sub

' A new String from a text with its length before it.
Private Function TakeText(ByVal F As LongLong) As LongLong
    Dim n As LongLong, b As LongLong, s As LongLong, k As LongLong, m As Long
    n = TakeWord(F)
    If n = 65535 Then
        RecordTake F, VarPtr(m), 4
        n = m And &HFFFFFFFF^
        If n = 4294967295^ Then RecordTake F, VarPtr(n), 8
        If n < 0 Then RaiseNumber 13
    End If
    s = StrAlloc(n * 2)
    If n = 0 Then TakeText = s: Exit Function
    On Error GoTo Failed
    ' the bytes go to the end of the room, so that ASCII can be spread out in place
    b = s + n
    RecordTake F, b, n
    For k = 0 To n - 1
        If MemByte(b + k) >= 128 Then Exit For
    Next
    If k = n Then
        For k = 0 To n - 1
            MemInteger(s + k * 2) = MemByte(b + k)
        Next
    Else
        b = MemAlloc(n)
        MemCopy b, s + n, n
        k = SysAnsiDecode(b, n, s)
        MemFree b
        MemLongLong(s - 8) = k * 2
        MemInteger(s + k * 2) = 0
    End If
    TakeText = s
    Exit Function
Failed:
    StrFree s
    RaisePending
End Function

Private Sub GetVariant(ByVal F As LongLong, ByRef W As Waste, ByVal V As LongLong)
    Dim t As Long, x(0 To 2) As LongLong
    VarCheckChange V
    t = TakeWord(F)
    Select Case t
    Case 0, 1
    Case VT_STRING: x(1) = TakeText(F)
    Case VT_ERROR: RecordTake F, VarPtr(x(1)), 4
    Case VT_DECIMAL
        RecordTake F, VarPtr(x(0)), 16
        PlainFix t, VarPtr(x(0)), 1
    Case 2 To 7, VT_BOOLEAN, VT_BYTE, VT_LONGLONG, VT_LONG128
        RecordTake F, VarPtr(x(1)), PlainSize(t)
        PlainFix t, VarPtr(x(1)), 1
    Case VT_ARRAY + 2 To VT_ARRAY + 8, VT_ARRAY + VT_BOOLEAN, VT_ARRAY + VT_VARIANT, VT_ARRAY + VT_DECIMAL, VT_ARRAY + VT_BYTE, _
        VT_ARRAY + VT_LONGLONG, VT_ARRAY + VT_LONG128
        x(1) = TakeArray(F, W, t - VT_ARRAY, 0)
    Case VT_OBJECT, VT_RECORD, VT_ARRAY + VT_OBJECT, VT_ARRAY + VT_RECORD: RaiseNumber 13
    Case Else: RaiseNumber 458
    End Select
    x(0) = x(0) Or t
    ' what may hold objects goes later
    If MemInteger(V) = VT_STRING Then
        VarFree V
    ElseIf MemInteger(V) = VT_OBJECT Or (MemInteger(V) >= VT_RECORD And MemInteger(V) <> VT_LONG128) Then
        Later W, V
    End If
    MemCopy V, VarPtr(x(0)), 24
End Sub

' A new array from its bounds and elements; 0 when there are no dimensions. Info as in PutAny.
Private Function TakeArray(ByVal F As LongLong, ByRef W As Waste, ByVal T As Long, ByVal Info As LongLong) As LongLong
    Dim n As LongLong, k As LongLong, b(0 To 121) As LongLong, big As Boolean, l As Long, esize As LongLong, kind As LongLong, ui As LongLong
    Dim total As LongLong
    n = TakeWord(F)
    If n >= 32768 Then big = True: n = n - 32768
    If n = 0 Then Exit Function
    If n > 60 Then RaiseNumber 13
    For k = n - 1 To 0 Step -1
        If big Then
            RecordTake F, VarPtr(b(120)), 16
        Else
            RecordTake F, VarPtr(l), 4
            b(120) = l
            RecordTake F, VarPtr(l), 4
            b(121) = l
        End If
        If b(120) < 0 Then RaiseNumber 13
        If b(121) > 9223372036854775807^ - b(120) Then RaiseNumber 13
        b(k * 2) = b(121)
        b(k * 2 + 1) = b(121) + b(120) - 1
    Next
    esize = PlainSize(T)
    If T = VT_STRING Then
        If Info <> 0 Then esize = Info * 2 Else esize = 8: kind = 1
    ElseIf T = VT_VARIANT Then
        esize = 24
        kind = 5
    ElseIf T = VT_RECORD Then
        esize = MemLongLong(Info + FL_SIZE)
        kind = MemLongLong(Info + FL_HOLDS)
        ui = MemLongLong(Info + FL_INFO)
    End If
    TakeArray = ArrNew(n, esize, kind, ui, 0, VarPtr(b(0)))
    On Error GoTo Failed
    GetElements F, W, T, TakeArray, Info
    Exit Function
Failed:
    ' (its elements hold nothing but what came from the file: no objects)
    ArrFree TakeArray
    RaisePending
End Function

Private Sub GetElements(ByVal F As LongLong, ByRef W As Waste, ByVal T As Long, ByVal D As LongLong, ByVal Info As LongLong)
    If T = VT_STRING Then
        If MemLongLong(D + AD_EKIND) = 0 Then Info = MemLongLong(D + AD_ESIZE) \ 2 Else Info = 0
    End If
    GetRun F, W, T, MemLongLong(D + AD_DATA), ArrTotal(D), MemLongLong(D + AD_ESIZE), Info
End Sub

Private Sub GetRun(ByVal F As LongLong, ByRef W As Waste, ByVal T As Long, ByVal P As LongLong, ByVal Count As LongLong, _
    ByVal Stride As LongLong, ByVal Info As LongLong)
    Dim k As LongLong
    If PlainSize(T) = Stride Then
        RecordTake F, P, Count * Stride
        PlainFix T, P, Count
        Exit Sub
    End If
    For k = 0 To Count - 1
        GetAny F, W, T, P + k * Stride, Info, True
    Next
End Sub

Private Sub GetRecord(ByVal F As LongLong, ByRef W As Waste, ByVal P As LongLong, ByVal Layout As LongLong)
    Dim k As LongLong, m As LongLong
    m = Layout + FL_FIRST
    For k = 1 To MemLongLong(Layout + FL_COUNT)
        GetRun F, W, MemLongLong(m + 8), P + MemLongLong(m), MemLongLong(m + 16), MemLongLong(m + 24), MemLongLong(m + 32)
        m = m + FM_BYTES
    Next
End Sub
