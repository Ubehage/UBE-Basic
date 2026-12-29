Attribute VB_Name = "VariantArrays"
' Arrays and user-defined types in Variants (compiler/DESIGN.md "Arrays in Variants"). Every V, Dst, Src and Out is the
' address of a Variant. A Variant that holds an array has the type word 8192 + the word of its elements at +0, the
' array's descriptor (Runtime, "arrays"; 0: no array yet) at +8 and the elements' type info at +16 (a class's or a
' Type's, else 0). One that holds a Type has the word 36, its own copy of the Type at +8 and the type info at +16.
Option Explicit

Private Const VT_STRING As Long = 8
Private Const VT_OBJECT As Long = 9
Private Const VT_VARIANT As Long = 12
Private Const VT_DECIMAL As Long = 14
Private Const VT_BYTE As Long = 17
Private Const VT_RECORD As Long = 36
Private Const VT_LONG128 As Long = 128
Private Const VT_ARRAY As Long = 8192
Private Const VT_BYREF As Long = 16384    ' a reference (VariantRefs.bas)

Private Const AD_DIMS As Long = 0
Private Const AD_FLAGS As Long = 8
Private Const AD_LOCKS As Long = 16
Private Const AD_ESIZE As Long = 24
Private Const AD_INFO As Long = 40
Private Const AD_DATA As Long = 48
Private Const AD_BOUNDS As Long = 56

Private Type Box
    Word As LongLong
    Value As LongLong
    More As LongLong
End Type

' An array's descriptor with up to 60 dimensions.
Private Type Descriptor
    A(0 To 127) As LongLong
End Type

Private Function VtOf(ByVal V As LongLong) As Long
    VtOf = MemInteger(V) And &H7FFF&
End Function

' ---------------------------------------------------------------- the elements of an array in a Variant

' The descriptor of the array V holds. Error 13 when it holds none, 9 when the array has no bounds yet.
Public Function VarArrayOf(ByVal V As LongLong) As LongLong
    Dim t As Long
    t = VtOf(V)
    If t < VT_ARRAY Then
        If t = VT_OBJECT Then RaiseNumber 438
        RaiseNumber 13
    End If
    VarArrayOf = MemLongLong(V + 8)
    If VarArrayOf = 0 Then RaiseNumber 9
End Function

' The address of the element of array D with the N indices (LongLongs) at Idx.
Private Function ElementAt(ByVal D As LongLong, ByVal N As LongLong, ByVal Idx As LongLong) As LongLong
    Dim k As LongLong, at As LongLong, o As LongLong, cnt As LongLong, p As LongLong
    If MemLongLong(D + AD_DIMS) <> N Then RaiseNumber 9
    k = N - 1
    Do
        p = D + AD_BOUNDS + 16 * k
        cnt = MemLongLong(p)
        ' (an index below the lower bound by more than a LongLong counts would wrap round, back into the array)
        If MemLongLong(Idx + 8 * k) < MemLongLong(p + 8) Then RaiseNumber 9
        If MemLongLong(Idx + 8 * k) > MemLongLong(p + 8) + (cnt - 1) Then RaiseNumber 9
        o = MemLongLong(Idx + 8 * k) - MemLongLong(p + 8)
        at = at * cnt + o
        k = k - 1
    Loop Until k < 0
    ElementAt = MemLongLong(D + AD_DATA) + at * MemLongLong(D + AD_ESIZE)
End Function

' Dst becomes a Variant of type Vt that borrows the value at P: nothing is copied, and nobody frees it.
Public Sub Borrow(ByVal Dst As LongLong, ByVal P As LongLong, ByVal Vt As Long, ByVal Info As LongLong)
    Dim n As LongLong
    Select Case Vt
    Case VT_VARIANT
        If (MemInteger(P) And VT_BYREF) <> 0 Then P = VarView(P, Dst)      ' an element of a ParamArray
        If P = Dst Then Exit Sub
        MemLongLong(Dst) = MemLongLong(P)
        MemLongLong(Dst + 8) = MemLongLong(P + 8)
        MemLongLong(Dst + 16) = MemLongLong(P + 16)
        Exit Sub
    Case VT_DECIMAL
        MemLongLong(Dst) = MemLongLong(P) Or VT_DECIMAL
        MemLongLong(Dst + 8) = MemLongLong(P + 8)
        Exit Sub
    Case VT_LONG128
        MemLongLong(Dst) = Vt
        MemLong128(Dst + 8) = MemLong128(P)
        Exit Sub
    Case VT_RECORD: n = P
    Case 2, 11: n = MemInteger(P)
    Case 3, 4: n = MemLong(P)
    Case VT_BYTE: n = MemByte(P)
    Case Else: n = MemLongLong(P)
    End Select
    MemLongLong(Dst) = Vt
    MemLongLong(Dst + 8) = n
    MemLongLong(Dst + 16) = Info
End Sub

' V(indices): the address of a Variant with the element, borrowed: the element itself when the array's elements are
' Variants, else Out, made to show it. When V holds an object, what its default member gives, in Hold (Late.IndexObject;
' Kinds: the types the indices have in the program).
Public Function VarElem(ByVal V As LongLong, ByVal N As LongLong, ByVal Idx As LongLong, ByVal Out As LongLong, _
    ByVal Hold As LongLong, ByVal Kinds As LongLong) As LongLong
    Dim d As LongLong, p As LongLong, t As Long
    If VtOf(V) = VT_OBJECT Then
        VarFree Hold
        IndexObject V, N, Idx, Kinds, 3, 0, Hold
        VarElem = Hold
        Exit Function
    End If
    d = VarArrayOf(V)
    p = ElementAt(d, N, Idx)
    t = VtOf(V) - VT_ARRAY
    If t = VT_VARIANT Then VarElem = p: Exit Function
    Borrow Out, p, t, MemLongLong(d + AD_INFO)
    VarElem = Out
End Function

' The same for an array itself.
Public Function VarElementAt(ByVal D As LongLong, ByVal N As LongLong, ByVal Idx As LongLong) As LongLong
    VarElementAt = ElementAt(D, N, Idx)
End Function

' A new array with copies of the elements at P (type word Vt, type info Info, Size bytes each), which are in a Type; Bounds: (number
' of elements, lower bound) of each of the N dimensions.
Public Function VarInlineArray(ByVal P As LongLong, ByVal Vt As Long, ByVal Info As LongLong, ByVal Size As LongLong, _
    ByVal N As LongLong, ByVal Bounds As LongLong) As LongLong
    Dim d As Descriptor
    d.A(0) = N: d.A(1) = 1: d.A(3) = Size: d.A(4) = VarKind(Vt, Info): d.A(5) = Info: d.A(6) = P
    MemCopy VarPtr(d) + AD_BOUNDS, Bounds, 16 * N
    VarInlineArray = ArrCopy(VarPtr(d))
End Function

' Out (which holds nothing) keeps the array D locked until it is freed (Variants.VarFree).
Public Sub ArrHold(ByVal D As LongLong, ByVal Out As LongLong)
    Dim n As LongLong
    n = AtomicAdd(MemLongLong(D + AD_LOCKS), 1)
    MemLongLong(Out) = VT_BYREF + VT_ARRAY
    MemLongLong(Out + 8) = D
    MemLongLong(Out + 16) = -1
End Sub

' The address of the element V(indices).
Public Function VarElemAt(ByVal V As LongLong, ByVal N As LongLong, ByVal Idx As LongLong) As LongLong
    VarElemAt = ElementAt(VarArrayOf(V), N, Idx)
End Function

' V(indices) = Src, a temporary (its contents move): converted to the type of the elements.
Public Sub VarElemLet(ByVal V As LongLong, ByVal N As LongLong, ByVal Idx As LongLong, ByVal Src As LongLong, ByVal Kinds As LongLong)
    Dim d As LongLong, p As LongLong
    If VtOf(V) = VT_OBJECT Then StoreObject V, N, Idx, Kinds, 4, Src: Exit Sub
    d = VarArrayOf(V)
    p = ElementAt(d, N, Idx)
    VarPut p, VtOf(V) - VT_ARRAY, MemLongLong(d + AD_INFO), Src
End Sub

' The variable, element or member at P, of type word Vt, becomes Src (a temporary) converted to that type.
Public Sub VarPut(ByVal P As LongLong, ByVal Vt As Long, ByVal Info As LongLong, ByVal Src As LongLong)
    Dim old As LongLong, w As LongLong, d As Double, f As Single, x As Decimal, b As Boolean
    Select Case Vt
    Case VT_VARIANT: VarMove P, Src
    Case VT_STRING
        If VtOf(Src) = VT_STRING Then
            w = MemLongLong(Src + 8)
            MemLongLong(Src) = 0
            MemLongLong(Src + 8) = 0
        Else
            w = VarToStr(Src, 0)
        End If
        old = MemLongLong(P)
        MemLongLong(P) = w
        StrFree old
    Case 2
        w = VarToWhole(Src, 16, 0)
        If w < -32768 Or w > 32767 Then RaiseNumber 6
        MemInteger(P) = w
    Case 3
        w = VarToWhole(Src, 32, 0)
        If w < -2147483648^ Or w > 2147483647 Then RaiseNumber 6
        MemLong(P) = w
    Case 20
        w = VarToWhole(Src, 64, 0)
        MemLongLong(P) = w
    Case VT_BYTE
        w = VarToWhole(Src, 8, 0)
        If w < 0 Or w > 255 Then RaiseNumber 6
        MemByte(P) = w
    Case 4
        f = VarToDouble(Src, True, 0)
        MemLong(P) = MemLong(VarPtr(f))
    Case 5
        d = VarToDouble(Src, False, 0)
        MemLongLong(P) = MemLongLong(VarPtr(d))
    Case 7
        d = VarToDate(Src, 0)
        MemLongLong(P) = MemLongLong(VarPtr(d))
    Case 6
        w = VarToCurrency(Src, 0)
        MemLongLong(P) = w
    Case 11
        b = VarToBoolean(Src, 0, 0)
        MemInteger(P) = CInt(b)
    Case VT_DECIMAL
        x = VarToDecimal(Src, 0)
        MemLongLong(P) = MemLongLong(VarPtr(x))
        MemLongLong(P + 8) = MemLongLong(VarPtr(x) + 8)
    Case VT_LONG128: MemLong128(P) = VarToLong128(Src, 0)
    Case VT_RECORD
        If VtOf(Src) <> VT_RECORD Or MemLongLong(Src + 16) <> Info Then RaiseNumber 13
        If MemLongLong(Src + 8) = 0 Then RaiseNumber 13
        UdtMove P, MemLongLong(Src + 8), Info
    Case VT_OBJECT
        ' the default member of the object there
        VarDefaultLet MemLongLong(P), Src
    Case Else: RaiseNumber 13
    End Select
End Sub

' V holds an object: the Let (Kind 4) or Set (8) of its default member.
Private Sub StoreObject(ByVal V As LongLong, ByVal N As LongLong, ByVal Idx As LongLong, ByVal Kinds As LongLong, ByVal Kind As Long, _
    ByVal Src As LongLong)
    Dim t As Box
    IndexObject V, N, Idx, Kinds, Kind, Src, VarPtr(t)
    VarFree VarPtr(t)
End Sub

' Set V(indices) = Src, a temporary that must hold an object (error 424). The object must be of the elements' class.
Public Sub VarElemSet(ByVal V As LongLong, ByVal N As LongLong, ByVal Idx As LongLong, ByVal Src As LongLong, ByVal Kinds As LongLong)
    Dim d As LongLong, p As LongLong
    If VtOf(Src) <> VT_OBJECT Then RaiseNumber 424
    If VtOf(V) = VT_OBJECT Then StoreObject V, N, Idx, Kinds, 8, Src: Exit Sub
    d = VarArrayOf(V)
    p = ElementAt(d, N, Idx)
    VarPutObject p, VtOf(V) - VT_ARRAY, MemLongLong(d + AD_INFO), Src
End Sub

' Set of the variable or element at P, of type word Vt, to the object in Src (a temporary).
Public Sub VarPutObject(ByVal P As LongLong, ByVal Vt As Long, ByVal Info As LongLong, ByVal Src As LongLong)
    Dim o As LongLong, old As LongLong
    If Vt = VT_VARIANT Then VarMove P, Src: Exit Sub
    If Vt <> VT_OBJECT Then RaiseNumber 13
    o = MemLongLong(Src + 8)
    If o <> 0 And Info <> 0 Then
        o = ObjTake(o, Info)
        If o = 0 Then RaiseNumber 13
    End If
    ' the count moves with the pointer
    MemLongLong(Src) = 0
    MemLongLong(Src + 8) = 0
    old = MemLongLong(P)
    MemLongLong(P) = o
    If old <> 0 Then ObjRelease old
End Sub

' LBound and UBound of the array V holds.
Public Function VarBound(ByVal V As LongLong, ByVal Dimension As LongLong, ByVal Upper As Long) As LongLong
    VarBound = ArrBound(VarArrayOf(V), Dimension, Upper)
End Function

' ---------------------------------------------------------------- whole arrays

' x() = V: a new array (0 for none) for an array variable whose elements have the type word Vt and the type info Info.
' Error 13 when V holds another kind of array. Move: V is a temporary, its array is taken over. Objects of another
' class are cast one by one; Bytes also come from text.
Public Function VarToArray(ByVal V As LongLong, ByVal Vt As Long, ByVal Info As LongLong, ByVal Move As Long) As LongLong
    Dim d As LongLong
    If VtOf(V) = VT_STRING And Vt = VT_BYTE Then
        VarToArray = BytesFromStr(MemLongLong(V + 8))
        Exit Function
    End If
    If VtOf(V) <> VT_ARRAY + Vt Then RaiseNumber 13
    If Vt = VT_RECORD And MemLongLong(V + 16) <> Info Then RaiseNumber 13
    d = MemLongLong(V + 8)
    If d = 0 Then Exit Function
    If Vt = VT_OBJECT And MemLongLong(V + 16) <> Info Then
        VarToArray = CastObjects(d, Info)
    ElseIf Move <> 0 Then
        VarToArray = d
        MemLongLong(V) = 0
        MemLongLong(V + 8) = 0
    Else
        VarToArray = ArrCopy(d)
    End If
End Function

' A copy of the array D of objects for elements of the class Info.
Private Function CastObjects(ByVal D As LongLong, ByVal Info As LongLong) As LongLong
    Dim r As LongLong, k As LongLong, n As LongLong, p As LongLong, o As LongLong
    n = ArrTotal(D)
    p = MemLongLong(D + AD_DATA)
    For k = 0 To n - 1
        o = MemLongLong(p + 8 * k)
        If o <> 0 Then
            If ObjCast(o, Info) = 0 Then RaiseNumber 13
        End If
    Next
    r = ArrCopy(D)
    MemLongLong(r + AD_INFO) = Info
    p = MemLongLong(r + AD_DATA)
    For k = 0 To n - 1
        o = MemLongLong(p + 8 * k)
        If o <> 0 Then MemLongLong(p + 8 * k) = ObjTake(o, Info)
    Next
    CastObjects = r
End Function

' A new array of Bytes (from 0) with the bytes of the String S; "" gives an array without elements.
Public Function BytesFromStr(ByVal S As LongLong) As LongLong
    Dim b As Box, n As LongLong, d As LongLong
    n = StrLenB(S)
    b.Value = n - 1
    d = ArrNew(1, 1, 0, 0, 0, VarPtr(b))
    If n > 0 Then MemCopy MemLongLong(d + AD_DATA), S, n
    BytesFromStr = d
End Function

' A new String with the bytes of the array of Bytes D (0: none); error 13 for more than one dimension.
Public Function StrFromBytes(ByVal D As LongLong) As LongLong
    Dim n As LongLong, r As LongLong
    If D = 0 Then Exit Function
    If MemLongLong(D + AD_DIMS) <> 1 Then RaiseNumber 13
    n = MemLongLong(D + AD_BOUNDS)
    If n = 0 Then Exit Function
    r = StrAlloc(n)
    MemCopy r, MemLongLong(D + AD_DATA), n
    StrFromBytes = r
End Function

' ReDim [Preserve] of V with elements of type word Vt and type info Info (Vt 0: no As, the elements stay as they are,
' or are Variants). Preserve needs an array in V, of the same type (error 13); it may move the last lower bound. A V that
' refers to an array variable changes that, and its elements keep their type (error 13).
Public Sub VarRedim(ByVal V As LongLong, ByVal Keep As Long, ByVal Vt As Long, ByVal Info As LongLong, _
    ByVal Dims As LongLong, ByVal Bounds As LongLong)
    Dim t As Long, d As LongLong, r As Box
    If (MemInteger(V) And VT_BYREF) <> 0 Then
        t = MemInteger(V) And &H3FFF&
        If t = VT_VARIANT Then
            V = MemLongLong(V + 8)
        Else
            If t < VT_ARRAY Then RaiseNumber 13
            If Vt <> 0 And (Vt <> t - VT_ARRAY Or Info <> MemLongLong(V + 16)) Then RaiseNumber 13
            Vt = t - VT_ARRAY
            Info = MemLongLong(V + 16)
            V = MemLongLong(V + 8)
            If Keep <> 0 And MemLongLong(V) <> 0 Then
                KeepElements V, Vt, Info, Dims, Bounds
            Else
                ArrRedim V, 0, Dims, VarSize(Vt, Info), VarKind(Vt, Info), Info, Bounds
            End If
            Exit Sub
        End If
    End If
    t = VtOf(V)
    If t >= VT_ARRAY Then
        d = MemLongLong(V + 8)
        If d <> 0 Then
            If MemLongLong(d + AD_LOCKS) <> 0 Then RaiseNumber 10
        End If
        If Vt = 0 Then
            Vt = t - VT_ARRAY
            Info = MemLongLong(V + 16)
        ElseIf Keep <> 0 And (Vt <> t - VT_ARRAY Or Info <> MemLongLong(V + 16)) Then
            RaiseNumber 13
        End If
    ElseIf Keep <> 0 Then
        RaiseNumber 13
    ElseIf Vt = 0 Then
        Vt = VT_VARIANT
    End If
    If Keep <> 0 And d <> 0 Then
        KeepElements V + 8, Vt, Info, Dims, Bounds
        Exit Sub
    End If
    ' the old value goes first; a ReDim that fails leaves V Empty
    VarFree V
    r.Value = ArrNew(Dims, VarSize(Vt, Info), VarKind(Vt, Info), Info, 0, Bounds)
    r.Word = VT_ARRAY + Vt
    r.More = Info
    VarMove V, VarPtr(r)
End Sub

' ReDim Preserve of the array whose descriptor is at Slot; the last lower bound may move.
Private Sub KeepElements(ByVal Slot As LongLong, ByVal Vt As Long, ByVal Info As LongLong, ByVal Dims As LongLong, ByVal Bounds As LongLong)
    Dim d As LongLong, b As LongLong, lo As LongLong
    d = MemLongLong(Slot)
    If (MemLongLong(d + AD_FLAGS) And 1) <> 0 Or MemLongLong(d + AD_LOCKS) <> 0 Then RaiseNumber 10
    If MemLongLong(d + AD_DIMS) <> Dims Then RaiseNumber 9
    b = d + AD_BOUNDS + 16 * (Dims - 1) + 8
    lo = MemLongLong(b)
    MemLongLong(b) = MemLongLong(Bounds + 16 * (Dims - 1))
    On Error GoTo Failed
    ArrRedim Slot, 1, Dims, MemLongLong(d + AD_ESIZE), VarKind(Vt, Info), Info, Bounds
    Exit Sub
Failed:
    MemLongLong(b) = lo
    RaisePending
End Sub

' The size and the kind (Runtime, "arrays") of an element of type word Vt.
Private Function VarSize(ByVal Vt As Long, ByVal Info As LongLong) As LongLong
    Select Case Vt
    Case VT_BYTE: VarSize = 1
    Case 2, 11: VarSize = 2
    Case 3, 4: VarSize = 4
    Case VT_VARIANT: VarSize = 24
    Case VT_DECIMAL, VT_LONG128: VarSize = 16
    Case VT_RECORD: VarSize = MemLongLong(Info)
    Case Else: VarSize = 8
    End Select
End Function

Private Function VarKind(ByVal Vt As Long, ByVal Info As LongLong) As LongLong
    Select Case Vt
    Case VT_STRING: VarKind = 1
    Case VT_OBJECT: VarKind = 2
    Case VT_VARIANT: VarKind = 5
    Case VT_RECORD: If MemLongLong(Info + 8) <> 0 Then VarKind = 3
    End Select
End Function

' Erase V: its array goes, its type stays (as an array variable without bounds). Error 13 when V holds no array.
Public Sub VarErase(ByVal V As LongLong)
    Dim t As Long
    If (MemInteger(V) And VT_BYREF) <> 0 Then
        t = MemInteger(V) And &H3FFF&
        V = MemLongLong(V + 8)
        If t <> VT_VARIANT Then
            If t < VT_ARRAY Then RaiseNumber 13
            ArrErase V
            Exit Sub
        End If
    End If
    If VtOf(V) < VT_ARRAY Then RaiseNumber 13
    ArrErase V + 8
End Sub

' ---------------------------------------------------------------- For Each

' For Each over V, which holds no object (Late.VarEachObject): the descriptor of its array. Error 13 when V holds no array, 92 when the array has no bounds yet.
Public Function VarEachArray(ByVal V As LongLong) As LongLong
    Dim t As Long
    t = VtOf(V)
    If t < VT_ARRAY Then RaiseNumber 13
    VarEachArray = MemLongLong(V + 8)
    If VarEachArray = 0 Then RaiseNumber 92
End Function

' The Variant variable of a For Each at Dst becomes a copy of the element at P (type word Vt, type info Info).
Public Sub VarEachLet(ByVal Dst As LongLong, ByVal P As LongLong, ByVal Vt As Long, ByVal Info As LongLong)
    Dim t As Box, c As Box, w As Long
    w = VtOf(Dst)
    If w < VT_STRING Then
        ' numbers follow each other without anything to free or copy
        If Vt = VT_VARIANT Then w = VtOf(P) Else w = Vt
        If w < VT_STRING Then Borrow Dst, P, Vt, Info: Exit Sub
    End If
    VarCheckChange Dst
    Borrow VarPtr(t), P, Vt, Info
    VarCopy VarPtr(c), VarPtr(t)
    VarMove Dst, VarPtr(c)
End Sub

' ---------------------------------------------------------------- user-defined types

' Dst (which holds nothing) gets the Type at Src (type info Info): a copy, or its contents (Move, a temporary).
Public Sub VarFromType(ByVal Dst As LongLong, ByVal Src As LongLong, ByVal Info As LongLong, ByVal Move As Long)
    Dim p As LongLong
    p = RecAlloc(Info)
    On Error GoTo Failed
    If Move <> 0 Then UdtMove p, Src, Info Else UdtAssign p, Src, Info
    MemLongLong(Dst) = VT_RECORD
    MemLongLong(Dst + 8) = p
    MemLongLong(Dst + 16) = Info
    Exit Sub
Failed:
    RecFree p, Info
    RaisePending
End Sub

' The address of the Type that V holds, of the type info Info; error 13 for anything else.
Public Function VarTypeAt(ByVal V As LongLong, ByVal Info As LongLong) As LongLong
    If VtOf(V) <> VT_RECORD Then RaiseNumber 13
    If MemLongLong(V + 16) <> Info Then RaiseNumber 13
    VarTypeAt = MemLongLong(V + 8)
End Function

' ---------------------------------------------------------------- the tests of Information

' Out (which holds nothing) becomes what VarType, IsArray and their kin look at: a copy of V, an array or a Type
' without its contents.
Public Sub VarLook(ByVal Out As LongLong, ByVal V As LongLong)
    Dim t As Long
    t = VtOf(V)
    If t < VT_RECORD Or t = VT_LONG128 Then VarCopy Out, V: Exit Sub
    MemLongLong(Out) = t
    MemLongLong(Out + 8) = 0
    MemLongLong(Out + 16) = MemLongLong(V + 16)
End Sub
