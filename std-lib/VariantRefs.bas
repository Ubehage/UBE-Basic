Attribute VB_Name = "VariantRefs"
' Variables given ByRef to Variant parameters, and the elements of a ParamArray (compiler/DESIGN.md "ByRef Variants").
' Such a Variant refers to the caller's variable: its type word is VT_BYREF + the variable's, at +8 is the address of
' the variable (of an array variable the slot that holds its descriptor, of a Type its storage) and at +16 the type info
' of its class, its Type or its elements. VT_BYREF + 12 refers to a Variant that is no reference itself. A reference is
' found only in a ByRef Variant parameter and in the array of a ParamArray; every copy of it is a copy of the value.
Option Explicit

Private Const VT_STRING As Long = 8
Private Const VT_OBJECT As Long = 9
Private Const VT_VARIANT As Long = 12
Private Const VT_RECORD As Long = 36
Private Const VT_ARRAY As Long = 8192
Private Const VT_BYREF As Long = 16384

Private Const AD_FLAGS As Long = 8
Private Const AD_LOCKS As Long = 16
Private Const CI_DEFAULTLET As Long = 48     ' in a class info: the procedure that takes the default value, or 0

Private Type Box
    Word As LongLong
    Value As LongLong
    More As LongLong
End Type

' Room for the program's Err (Runtime.ErrSave).
Private Type ErrBox
    A As Box
    B As Box
End Type

' The type of the variable the reference V refers to.
Private Function RefType(ByVal V As LongLong) As Long
    RefType = MemInteger(V) And &H3FFF&
End Function

Private Function IsRef(ByVal V As LongLong) As Boolean
    IsRef = (MemInteger(V) And VT_BYREF) <> 0
End Function

' The Variant that shows what the reference V refers to, borrowed: the caller's Variant itself, or Out.
Public Function VarView(ByVal V As LongLong, ByVal Out As LongLong) As LongLong
    Dim t As Long
    t = RefType(V)
    If t = VT_VARIANT Then VarView = MemLongLong(V + 8): Exit Function
    Borrow Out, MemLongLong(V + 8), t, MemLongLong(V + 16)
    VarView = Out
End Function

' The Variant variable that V is or refers to; error 13 when it refers to a variable of another type.
Public Function VarTarget(ByVal V As LongLong) As LongLong
    VarTarget = V
    If Not IsRef(V) Then Exit Function
    If RefType(V) <> VT_VARIANT Then RaiseNumber 13
    VarTarget = MemLongLong(V + 8)
End Function

' Dst (which holds nothing) becomes a reference to the Variant V, or to what V refers to.
Public Sub VarRefOf(ByVal Dst As LongLong, ByVal V As LongLong)
    If IsRef(V) Then
        MemLongLong(Dst) = MemLongLong(V)
        MemLongLong(Dst + 8) = MemLongLong(V + 8)
        MemLongLong(Dst + 16) = MemLongLong(V + 16)
    Else
        MemLongLong(Dst) = VT_BYREF + VT_VARIANT
        MemLongLong(Dst + 8) = V
        MemLongLong(Dst + 16) = 0
    End If
End Sub

' ---------------------------------------------------------------- stores

' V = Src where V may be a reference: Src (a temporary, its contents move) is converted to the variable's type. An array
' takes only an array of its own type (error 458), and not when it is fixed or locked (error 10).
Public Sub VarRefMove(ByVal V As LongLong, ByVal Src As LongLong)
    Dim t As Long, at As LongLong, info As LongLong, d As LongLong
    If Not IsRef(V) Then VarMove V, Src: Exit Sub
    t = RefType(V)
    at = MemLongLong(V + 8)
    info = MemLongLong(V + 16)
    If t < VT_ARRAY Then VarPut at, t, info, Src: Exit Sub
    If (MemInteger(Src) And &H7FFF&) <> t Then RaiseNumber 458
    If t = VT_ARRAY + VT_RECORD And MemLongLong(Src + 16) <> info Then RaiseNumber 458
    d = MemLongLong(at)
    If d <> 0 Then
        If (MemLongLong(d + AD_FLAGS) And 1) <> 0 Or MemLongLong(d + AD_LOCKS) <> 0 Then RaiseNumber 10
    End If
    ArrAssign at, VarToArray(Src, t - VT_ARRAY, info, 1), 1
End Sub

' Set V = Src, a temporary that must hold an object (error 424). An object variable takes objects of its class.
Public Sub VarRefSet(ByVal V As LongLong, ByVal Src As LongLong)
    If (MemInteger(Src) And &H7FFF&) <> VT_OBJECT Then RaiseNumber 424
    If IsRef(V) Then VarPutObject MemLongLong(V + 8), RefType(V), MemLongLong(V + 16), Src Else VarMove V, Src
End Sub

' Gives the count of P back.
Private Sub LetInside(ByVal P As LongLong, ByVal Fn As LongLong, ByVal Src As LongLong)
    On Error GoTo Failed
    ObjDefault Fn, P, Src
    ObjRelease P
    Exit Sub
Failed:
    ObjRelease P
    RaisePending
End Sub

' object = Src (a temporary): the Property Let of its default member. Nothing: error 91; no such member: error 438.
Public Sub VarDefaultLet(ByVal Obj As LongLong, ByVal Src As LongLong)
    Dim p As LongLong, fn As LongLong, list As LongLong, t As Variant
    If Obj = 0 Then RaiseNumber 91
    If ObjForeign(Obj) Then
        list = Src
        SysComDefault Obj, 4, VarPtr(list), 0, 0, VarPtr(t)
        Exit Sub
    End If
    p = Obj - MemLongLong(MemLongLong(Obj) - 8)
    fn = MemLongLong(MemLongLong(MemLongLong(p) - 16) + CI_DEFAULTLET)
    If fn = 0 Then
        p = ObjInside(p)
        If p = 0 Then RaiseNumber 438
        fn = MemLongLong(MemLongLong(MemLongLong(p) - 16) + CI_DEFAULTLET)
        If ProjectCarried Then If fn = 0 Then InsideDone
        If fn = 0 Then RaiseNumber 438
        If ProjectCarried Then
            ' (the value may have such an object in it too, so this one is held here)
            ObjAddRef p
            InsideDone
            LetInside p, fn, Src
            Exit Sub
        End If
    End If
    ObjAddRef Obj
    On Error GoTo Failed
    ObjDefault fn, p, Src
    ObjRelease Obj
    Exit Sub
Failed:
    ObjRelease Obj
    RaisePending
End Sub

' ---------------------------------------------------------------- elements

' V(indices) for a ByRef Variant parameter: the address of the element when it is a Variant, else Out, made a reference
' to it. An object in V: as VarElem.
Public Function VarElemRef(ByVal V As LongLong, ByVal N As LongLong, ByVal Idx As LongLong, ByVal Out As LongLong, _
    ByVal Hold As LongLong, ByVal Kinds As LongLong) As LongLong
    Dim t As Long, p As LongLong
    If (MemInteger(V) And &H7FFF&) = VT_OBJECT Then VarElemRef = VarElem(V, N, Idx, Out, Hold, Kinds): Exit Function
    p = VarElemAt(V, N, Idx)
    t = (MemInteger(V) And &H7FFF&) - VT_ARRAY
    If t = VT_VARIANT Then VarElemRef = p: Exit Function
    MemLongLong(Out) = VT_BYREF + t
    MemLongLong(Out + 8) = p
    MemLongLong(Out + 16) = MemLongLong(V + 16)
    VarElemRef = Out
End Function

' ---------------------------------------------------------------- For with a ByRef Variant parameter as its counter

' Out (which holds nothing) becomes the value of the variable that V refers to.
Private Sub ReadRef(ByVal V As LongLong, ByVal Out As LongLong)
    Dim b As Box
    VarLet Out, VarView(V, VarPtr(b))
End Sub

' As VarForStart; the counter keeps the type of the variable, which must take the first value.
Public Function VarRefForStart(ByVal V As LongLong, ByVal First As LongLong, ByVal Last As LongLong, ByVal Stp As LongLong, _
    ByVal Limit As LongLong, ByVal Increment As LongLong) As Boolean
    Dim c As Box, go As Boolean
    If IsRef(V) And RefType(V) <> VT_VARIANT Then
        go = VarForStart(VarPtr(c), First, Last, Stp, Limit, Increment)
        VarRefMove V, VarPtr(c)
        ReadRef V, VarPtr(c)
        VarRefForStart = VarForGoesOn(VarPtr(c), Limit, Increment)
        VarFree VarPtr(c)
    Else
        VarRefForStart = VarForStart(VarTarget(V), First, Last, Stp, Limit, Increment)
    End If
End Function

' As VarForNext. When the variable's type cannot hold the next value the loop ends and the variable keeps its value (as a
' For with a typed counter).
Public Function VarRefForNext(ByVal V As LongLong, ByVal Limit As LongLong, ByVal Increment As LongLong) As Boolean
    Dim c As Box, go As Boolean, e As ErrBox
    If IsRef(V) And RefType(V) <> VT_VARIANT Then
        ReadRef V, VarPtr(c)
        go = VarForNext(VarPtr(c), Limit, Increment)
        ErrSave VarPtr(e)
        On Error GoTo TooLarge
        VarRefMove V, VarPtr(c)
        On Error GoTo 0
        TerminateEnd 0, VarPtr(e)
        If Not go Then Exit Function
        VarFree VarPtr(c)
        ReadRef V, VarPtr(c)
        VarRefForNext = VarForGoesOn(VarPtr(c), Limit, Increment)
        VarFree VarPtr(c)
    Else
        VarRefForNext = VarForNext(VarTarget(V), Limit, Increment)
    End If
    Exit Function
TooLarge:
    Resume Done
Done:
    TerminateEnd 0, VarPtr(e)
End Function
