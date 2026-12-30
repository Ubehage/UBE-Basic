Attribute VB_Name = "Records"
' Members of what a Variant holds (compiler/DESIGN.md "Types in Variants"): v.Name where v is a Variant. An object in it goes
' to Late.LateCall; a Type is asked here for its field Name. The field is worked on where it is: v.A.B = 5 changes v.
' A type info (Runtime) has at +24 the address of the names of its fields, 0 for a Type of std-lib: +0 how many, +8 what Len
' gives, +16 the fields that the program uses so, FD_BYTES bytes each. V may be a reference (VariantRefs).
Option Explicit

Private Const UI_NAMES As Long = 24

Private Const FD_NAME As Long = 8            ' (+0: the type info of its Type, for the place that found it last) in lower case
Private Const FD_AT As Long = 16             ' its place in the Type
Private Const FD_WORD As Long = 24           ' its type word, of an array that of its elements
Private Const FD_DIMS As Long = 32           ' 0: no array, -1: an array without bounds of its own, else how many dimensions
Private Const FD_INFO As Long = 40           ' of a Type or a class
Private Const FD_FIXED As Long = 48          ' String * n: n
Private Const FD_STRIDE As Long = 56         ' the bytes of one element
Private Const FD_BOUNDS As Long = 64         ' of an array with bounds: (number of elements, lower bound) of each dimension, as in a descriptor
Private Const FD_BYTES As Long = 72

Private Const LK_METHOD As Long = 1
Private Const LK_READ As Long = 3
Private Const LK_LET As Long = 4
Private Const LK_SET As Long = 8
Private Const LK_SAFE As Long = 32

Private Const VT_STRING As Long = 8
Private Const VT_OBJECT As Long = 9
Private Const VT_VARIANT As Long = 12
Private Const VT_RECORD As Long = 36
Private Const VT_ARRAY As Long = 8192
Private Const VT_BYREF As Long = 16384

Private Type Box
    Word As LongLong
    Value As LongLong
    More As LongLong
End Type
Private Type Places
    A(0 To 63) As LongLong
End Type

' A field, or an element of it.
Private Type Field
    Ref As Box                               ' a reference to it
    Fixed As LongLong                        ' it is a String * Fixed at Ref.Value
    Whole As LongLong                        ' it is a whole array with bounds of its own: its FD_ record
    Rest As Boolean                          ' it holds an array or an object, which the arguments are for
End Type

' ---------------------------------------------------------------- what V holds

' The address of the Type that V holds or refers to, and its type info; 0 when it is none.
Private Function TypeAt(ByVal V As LongLong, ByRef Info As LongLong) As LongLong
    Dim t As Long
    t = MemInteger(V) And &H7FFF&
    If t = VT_BYREF + VT_VARIANT Then V = MemLongLong(V + 8): t = MemInteger(V) And &H7FFF&
    If t <> VT_RECORD And t <> VT_BYREF + VT_RECORD Then Exit Function
    Info = MemLongLong(V + 16)
    TypeAt = MemLongLong(V + 8)
End Function

' The object that V holds or refers to; error 424 when it is none.
Private Function ObjectAt(ByVal V As LongLong) As LongLong
    Dim t As Long
    t = MemInteger(V) And &H7FFF&
    If t = VT_BYREF + VT_VARIANT Then V = MemLongLong(V + 8): t = MemInteger(V) And &H7FFF&
    If t = VT_OBJECT Then
        ObjectAt = MemLongLong(V + 8)
    ElseIf t = VT_BYREF + VT_OBJECT Then
        ObjectAt = MemLongLong(MemLongLong(V + 8))
    Else
        RaiseNumber 424
    End If
End Function

' The same, but not Nothing (error 91): CallNew V.Name(...).
Public Function VarObject(ByVal V As LongLong) As LongLong
    VarObject = ObjectAt(V)
    If VarObject = 0 Then RaiseNumber 91
End Function

' With V: V must hold an object (or Nothing) or a Type.
Public Sub VarNeedMembers(ByVal V As LongLong)
    Dim info As LongLong, p As LongLong
    If TypeAt(V, info) <> 0 Then Exit Sub
    p = ObjectAt(V)
End Sub

' Out (which holds nothing) keeps what V holds as long as Out lives: an object is counted, a Type is shared, not copied. Gives
' the Variant to go on with.
Public Function VarHold(ByVal Out As LongLong, ByVal V As LongLong) As LongLong
    Dim t As Long
    VarHold = Out
    t = MemInteger(V) And &H7FFF&
    If t = VT_BYREF + VT_VARIANT Then V = MemLongLong(V + 8): t = MemInteger(V) And &H7FFF&
    If t = VT_RECORD Then
        RecShare MemLongLong(V + 8)
        MemLongLong(Out) = VT_RECORD
        MemLongLong(Out + 8) = MemLongLong(V + 8)
        MemLongLong(Out + 16) = MemLongLong(V + 16)
    ElseIf t = VT_BYREF + VT_RECORD Then
        VarHold = V                          ' a Type variable, or in one that is held already
    ElseIf t = VT_OBJECT Then
        VarCopy Out, V
    End If                                   ' (anything else has no members)
End Function

' TypeOf V Is a Type.
Public Function VarIsType(ByVal V As LongLong, ByVal Info As LongLong) As Boolean
    Dim have As LongLong
    If TypeAt(V, have) <> 0 Then VarIsType = (have = Info)
End Function

' Len (Bytes 0) and LenB of V into Out (which holds nothing): of a Type its size, else of the text; Null of Null.
Public Sub VarLenOf(ByVal Out As LongLong, ByVal V As LongLong, ByVal Bytes As Long)
    Dim info As LongLong, n As LongLong, t As Variant
    If TypeAt(V, info) <> 0 Then
        n = MemLongLong(info)
        If Bytes = 0 And MemLongLong(info + UI_NAMES) <> 0 Then n = MemLongLong(MemLongLong(info + UI_NAMES) + 8)
    Else
        V = VarText(V, VarPtr(t))
        If MemInteger(V) = 1 Then MemLongLong(Out) = 1: Exit Sub
        n = StrLenB(MemLongLong(V + 8))
        If Bytes = 0 Then n = n \ 2
    End If
    MemLongLong(Out + 8) = n
    MemLongLong(Out) = 20
End Sub

' ---------------------------------------------------------------- the field

Private Function SameText(ByVal A As LongLong, ByVal B As LongLong) As Boolean
    Dim n As LongLong, k As LongLong
    n = StrLenB(A)
    If n <> StrLenB(B) Then Exit Function
    For k = 0 To n - 2 Step 2
        If MemInteger(A + k) <> MemInteger(B + k) Then Exit Function
    Next
    SameText = True
End Function

' The record of the field that the place Site (Late.LateCall) names. Error 438 when the Type Info has none.
Private Function FieldOf(ByVal Info As LongLong, ByVal Site As LongLong) As LongLong
    Dim r As LongLong, t As LongLong, k As LongLong
    r = MemLongLong(Site + 16)
    If r <> 0 Then
        If MemLongLong(r) = Info Then FieldOf = r: Exit Function
    End If
    t = MemLongLong(Info + UI_NAMES)
    If t = 0 Then RaiseNumber 438
    For k = 0 To MemLongLong(t) - 1
        r = t + 16 + FD_BYTES * k
        If SameText(MemLongLong(r + FD_NAME), MemLongLong(Site)) Then
            MemLongLong(Site + 16) = r
            FieldOf = r
            Exit Function
        End If
    Next
    RaiseNumber 438
End Function

' F becomes the field R of the Type at P, or its element when there are arguments for that. Keep: an array whose bounds can change
' is locked by Lock (which holds nothing) as long as that lives.
Private Sub FindField(ByVal P As LongLong, ByVal R As LongLong, ByVal Args As LongLong, ByVal Count As LongLong, F As Field, _
    ByVal Lock As LongLong)
    Dim s As Places, dims As LongLong, word As LongLong, d As LongLong, b As LongLong, k As LongLong, o As LongLong, n As LongLong
    P = P + MemLongLong(R + FD_AT)
    dims = MemLongLong(R + FD_DIMS)
    word = MemLongLong(R + FD_WORD)
    F.Ref.More = MemLongLong(R + FD_INFO)
    If dims = 0 Then
        If Count > 0 Then
            If word <> VT_VARIANT And word <> VT_OBJECT Then RaiseNumber 13
            F.Rest = True
        End If
    ElseIf Count = 0 Then
        If dims > 0 Then F.Whole = R
        F.Ref.Word = VT_BYREF + VT_ARRAY + word
        F.Ref.Value = P
        Exit Sub
    Else
        ReadIndexes Args, Count, VarPtr(s)
        If dims > 0 Then
            If Count <> dims Then RaiseNumber 9
            b = MemLongLong(R + FD_BOUNDS)
            For k = Count - 1 To 0 Step -1
                ' (an index far below the lower bound must not wrap round)
                n = MemLongLong(b + 16 * k)
                If s.A(k) < MemLongLong(b + 16 * k + 8) Then RaiseNumber 9
                If s.A(k) > MemLongLong(b + 16 * k + 8) + (n - 1) Then RaiseNumber 9
                o = o * n + (s.A(k) - MemLongLong(b + 16 * k + 8))
            Next
            P = P + o * MemLongLong(R + FD_STRIDE)
        Else
            d = MemLongLong(P)
            If d = 0 Then RaiseNumber 9
            P = VarElementAt(d, Count, VarPtr(s))
            If Lock <> 0 Then ArrHold d, Lock
        End If
    End If
    F.Fixed = MemLongLong(R + FD_FIXED)
    F.Ref.Word = VT_BYREF + word
    F.Ref.Value = P
End Sub

' Out (which holds nothing) gets the value of F.
Private Sub ReadField(F As Field, ByVal Out As LongLong)
    If F.Whole <> 0 Then
        CopyWhole F.Whole, F.Ref.Value, Out
    ElseIf F.Fixed <> 0 Then
        MemLongLong(Out + 8) = StrFromFixed(F.Ref.Value, F.Fixed)
        MemLongLong(Out) = VT_STRING
    Else
        VarCopy Out, VarPtr(F.Ref)
    End If
End Sub

' Out gets a copy of the array field R at P, whose elements are in the Type itself.
Private Sub CopyWhole(ByVal R As LongLong, ByVal P As LongLong, ByVal Out As LongLong)
    If MemLongLong(R + FD_FIXED) <> 0 Then RaiseNumber 13
    MemLongLong(Out + 8) = VarInlineArray(P, MemLongLong(R + FD_WORD), MemLongLong(R + FD_INFO), MemLongLong(R + FD_STRIDE), _
        MemLongLong(R + FD_DIMS), MemLongLong(R + FD_BOUNDS))
    MemLongLong(Out + 16) = MemLongLong(R + FD_INFO)
    MemLongLong(Out) = VT_ARRAY + MemLongLong(R + FD_WORD)
End Sub

' F = Src (a temporary: its contents may be taken), or Set (Kind LK_SET).
Private Sub StoreField(F As Field, ByVal Src As LongLong, ByVal Kind As Long)
    Dim s As LongLong
    If F.Whole <> 0 Then RaiseNumber 10
    If F.Fixed <> 0 Then
        If Kind = LK_SET Then RaiseNumber 424
        s = VarToStr(Src, 0)
        StrFixSet F.Ref.Value, F.Fixed, s, 0
        StrFree s
    ElseIf Kind = LK_SET Then
        VarRefSet VarPtr(F.Ref), Src
    Else
        VarRefMove VarPtr(F.Ref), Src
    End If
End Sub

' ---------------------------------------------------------------- calls

' V.Name(Args), as Late.LateCall for an object. Kind has LK_SAFE when nothing can change V during the call.
Public Sub LateVar(ByVal V As LongLong, ByVal Site As LongLong, ByVal Kind As Long, ByVal Args As LongLong, _
    ByVal Count As Long, ByVal Names As LongLong, ByVal NameCount As Long, ByVal Out As LongLong)
    Dim p As LongLong
    If MemInteger(V) = VT_OBJECT Then
        p = MemLongLong(V + 8)
        If (Kind And LK_SAFE) <> 0 Then
            If p = 0 Then RaiseNumber 91
            LateCall p, Site, Kind And 31, Args, Count, Names, NameCount, Out
            Exit Sub
        End If
    Else
        Kind = Kind And 31
        If UseField(V, Site, Kind, Args, Count, NameCount, Out) Then Exit Sub
        p = ObjectAt(V)
    End If
    If p = 0 Then RaiseNumber 91
    ObjAddRef p                              ' (what is called may let go the Variant)
    On Error GoTo Failed
    LateCall p, Site, Kind, Args, Count, Names, NameCount, Out
    ObjRelease p
    Exit Sub
Failed:
    ObjRelease p
    RaisePending
End Sub

' The same for a field of a Type; False when V has none.
Private Function UseField(ByVal V As LongLong, ByVal Site As LongLong, ByVal Kind As Long, ByVal Args As LongLong, _
    ByVal Count As Long, ByVal NameCount As Long, ByVal Out As LongLong) As Boolean
    Dim p As LongLong, info As LongLong, f As Field, held As Box, view As Box, inner As LongLong
    p = TypeAt(V, info)
    If p = 0 Then Exit Function
    UseField = True
    If NameCount > 0 Then RaiseNumber 448
    If Kind = LK_LET Then
        If (MemInteger(MemLongLong(Args + 8 * Count)) And &H3FFF) = VT_OBJECT Then StoreValue V, Site, Args, Count, Out: Exit Function
    End If
    FindField p, FieldOf(info, Site), Args, Count, f, 0
    If Not f.Rest Then
        If Kind = LK_METHOD Then RaiseNumber 438
        If Kind >= LK_LET Then StoreField f, MemLongLong(Args + 8 * Count), Kind Else ReadField f, Out
        Exit Function
    End If
    ' the arguments are for the array or the object in it
    inner = VarView(VarPtr(f.Ref), VarPtr(view))
    If Kind >= LK_LET Then
        VarElemPutAny inner, Count, Args, MemLongLong(Args + 8 * Count), Kind
        Exit Function
    End If
    On Error GoTo FailedInner
    VarCopy Out, VarElemAny(inner, Count, Args, VarPtr(view), VarPtr(held))
    VarFree VarPtr(held)
    Exit Function
FailedInner:
    VarFree VarPtr(held)
    RaisePending
End Function

' A Let of an object: its value goes into the field.
Private Sub StoreValue(ByVal V As LongLong, ByVal Site As LongLong, ByVal Args As LongLong, ByVal Count As Long, ByVal Out As LongLong)
    Dim t As Box, done As Boolean
    LateReadValue VarPtr(t), MemLongLong(Args + 8 * Count)
    On Error GoTo Failed
    MemLongLong(Args + 8 * Count) = VarPtr(t)
    done = UseField(V, Site, LK_LET, Args, Count, 0, Out)
    VarFree VarPtr(t)
    Exit Sub
Failed:
    VarFree VarPtr(t)
    RaisePending
End Sub

' V.Name(Args) of which a member is wanted: the address of a Variant that is it, or refers to it in the Type (then in Out). Hold
' (which holds nothing) gets what an object gives. Keep: what is found stays there while the statement goes on, by Hold and Lock.
Public Function LateVarRef(ByVal V As LongLong, ByVal Site As LongLong, ByVal Args As LongLong, ByVal Count As Long, _
    ByVal Names As LongLong, ByVal NameCount As Long, ByVal Keep As Long, ByVal Out As LongLong, ByVal Hold As LongLong, _
    ByVal Lock As LongLong) As LongLong
    Dim p As LongLong, info As LongLong, f As Field, view As Box, inner As LongLong
    LateVarRef = Hold
    p = TypeAt(V, info)
    If p = 0 Then
        LateVar V, Site, LK_READ, Args, Count, Names, NameCount, Hold
        Exit Function
    End If
    If NameCount > 0 Then RaiseNumber 448
    If Keep = 0 Then Lock = 0
    FindField p, FieldOf(info, Site), Args, Count, f, Lock
    If f.Whole <> 0 Or f.Fixed <> 0 Then ReadField f, Hold: Exit Function
    If f.Rest Then
        inner = VarView(VarPtr(f.Ref), VarPtr(view))
        If Keep <> 0 And (MemInteger(inner) And &H7FFF&) >= VT_ARRAY And MemLongLong(inner + 8) <> 0 Then ArrHold MemLongLong(inner + 8), Lock
        inner = VarElemRefAny(inner, Count, Args, Out, Hold)
        If inner = Hold Or inner = Out Then LateVarRef = inner: Exit Function
        f.Ref.Word = VT_BYREF + VT_VARIANT
        f.Ref.Value = inner
        f.Ref.More = 0
    End If
    MemLongLong(Out) = f.Ref.Word
    MemLongLong(Out + 8) = f.Ref.Value
    MemLongLong(Out + 16) = f.Ref.More
    LateVarRef = Out
    ' a Variant in the Type may get something else meanwhile
    If Keep <> 0 And f.Ref.Word = VT_BYREF + VT_VARIANT Then LateVarRef = VarHold(Hold, Out)
End Function
