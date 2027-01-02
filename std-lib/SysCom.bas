Attribute VB_Name = "SysCom"
' COM (compiler/DESIGN.md "COM"): objects of other programs, called by name through IDispatch, CreateObject and GetObject; and
' the other way, what IUnknown and IDispatch of the program's own objects do. A Variant here and a VARIANT there have the same layout and
' type words, but text is a BSTR there and an array a SAFEARRAY. What the system has for this is in OleAut, of which win-lib and lin-lib have
' each their own; on Linux the only others are UBE's components.
Option Explicit

Private Const VT_STRING As Long = 8
Private Const VT_OBJECT As Long = 9
Private Const VT_ERROR As Long = 10
Private Const VT_VARIANT As Long = 12
Private Const VT_UNKNOWN As Long = 13
Private Const VT_DECIMAL As Long = 14
Private Const VT_I1 As Long = 16
Private Const VT_UI2 As Long = 18
Private Const VT_UI4 As Long = 19
Private Const VT_LONGLONG As Long = 20
Private Const VT_UI8 As Long = 21
Private Const VT_INT As Long = 22
Private Const VT_UINT As Long = 23
Private Const VT_HRESULT As Long = 25
Private Const VT_RECORD As Long = 36
Private Const VT_LONG128 As Long = 128
Private Const VT_ARRAY As Long = 8192
Private Const VT_BYREF As Long = 16384

Private Const LK_METHOD As Long = 1       ' as Late's
Private Const LK_READ As Long = 3
Private Const LK_LET As Long = 4
Private Const LK_SET As Long = 8
Private Const LK_BYNAME As Long = 16

Private Const E_NOTIMPL As Long = &H80004001
Private Const E_NOINTERFACE As Long = &H80004002
Private Const DISP_E_MEMBERNOTFOUND As Long = &H80020003
Private Const DISP_E_UNKNOWNNAME As Long = &H80020006
Private Const DISP_E_EXCEPTION As Long = &H80020009
Private Const DISP_E_BADPARAMCOUNT As Long = &H8002000E
Private Const DISPID_PROPERTYPUT As Long = -3
Private Const RPC_E_WRONG_THREAD As Long = &H8001010E

Private Const IID_TAIL As LongLong = &H46000000000000C0^    ' the second half of every IID that ends in C000-000000000046
Private Const ID_NAME As Long = &H8E554245                           ' the same as a member's number: questions of one's own don't go to other processes
Private Const IID_UBENAME As LongLong = &H4E616D6500554245^        ' SysComTypeName's own question, twice
Private Const IID_DISPATCH As LongLong = &H20400^
Private Const IID_ENUMVARIANT As LongLong = &H20404^
Private Const IID_PERSISTFILE As LongLong = &H10B^

Public Type Guid
    Lo As LongLong
    Hi As LongLong
End Type
Private Type Box
    Word As LongLong
    Value As LongLong
    More As LongLong
End Type
' Eight arguments: a VARIANT for each, then a place beside each.
Private Type Few
    A(0 To 47) As LongLong
End Type
Private Type Call1                 ' DISPPARAMS
    Args As LongLong
    Ids As LongLong
    Counts As LongLong             ' the arguments, and in the upper half the named ones
End Type
Public Type Trouble               ' EXCEPINFO
    Code As LongLong
    Source As LongLong
    Description As LongLong
    HelpFile As LongLong
    HelpContext As LongLong
    Reserved As LongLong
    Later As LongLong
    Scode As LongLong
End Type

' The thread is going to use COM. A program whose Declares may need it starts with this (CodeGen.GenerateEntry).
Public Sub SysComStart()
    OleStart
End Sub

' ---------------------------------------------------------------- text

' A new BSTR with the text of the String S (0 for vbNullString).
Public Function NewText(ByVal S As LongLong) As LongLong
    If S = 0 Then Exit Function
    If StrLenB(S) > 2147483647 Then RaiseNumber 14
    NewText = SysAllocStringByteLen(S, StrLenB(S))
    If NewText = 0 Then RaiseNumber 14
End Function

' A new String with the text of the BSTR B.
Public Function OwnText(ByVal B As LongLong) As LongLong
    Dim n As LongLong
    n = SysStringByteLen(B) And &HFFFFFFFF^
    If n And 1 Then n = n + 1
    OwnText = StrAlloc(n)
    If B <> 0 Then MemCopy OwnText, B, SysStringByteLen(B) And &HFFFFFFFF^
End Function

Private Function SameText(ByVal S As LongLong, ByVal B As LongLong) As Boolean
    Dim n As LongLong, k As LongLong
    If S = 0 Or B = 0 Then SameText = (S = B): Exit Function
    n = StrLenB(S)
    If n <> (SysStringByteLen(B) And &HFFFFFFFF^) Then Exit Function
    For k = 0 To n - 2 Step 2
        If MemInteger(S + k) <> MemInteger(B + k) Then Exit Function
    Next
    SameText = True
End Function

' ---------------------------------------------------------------- values

' Dst (which holds nothing) becomes a VARIANT with the value of the Variant Src (no reference).
Private Sub Outward(ByVal Dst As LongLong, ByVal Src As LongLong)
    Dim t As Long, p As LongLong
    t = MemInteger(Src) And &H7FFF&
    Select Case t
    Case VT_STRING
        MemLongLong(Dst + 8) = NewText(MemLongLong(Src + 8))
    Case VT_OBJECT
        MemLongLong(Dst + 8) = HandOut(MemLongLong(Src + 8))
    Case VT_RECORD, VT_LONG128
        RaiseNumber 458
    Case Is >= VT_ARRAY
        If t - VT_ARRAY = VT_RECORD Or t - VT_ARRAY = VT_LONG128 Then RaiseNumber 458
        MemLongLong(Dst + 8) = NewArray(MemLongLong(Src + 8), t - VT_ARRAY)
    Case Else
        MemCopy Dst, Src, 16
        Exit Sub
    End Select
    MemLongLong(Dst) = t
End Sub

' Dst (which holds nothing) becomes a Variant with the value of the VARIANT Src, which stays as it is.
Private Sub Homeward(ByVal Dst As LongLong, ByVal Src As LongLong)
    Dim t As Long, p As LongLong, b As Box, v As LongLong
    t = MemInteger(Src) And &HFFFF&
    v = MemLongLong(Src + 8)
    If (t And VT_BYREF) <> 0 Then
        If VariantCopyInd(VarPtr(b), Src) < 0 Then RaiseNumber 13
        On Error GoTo Failed
        Homeward Dst, VarPtr(b)
        Clear VarPtr(b), 1
        Exit Sub
    End If
    If t >= VT_ARRAY Then
        t = t - VT_ARRAY
        p = OwnArray(v, t)
        MemLongLong(Dst + 8) = p
        MemLongLong(Dst) = VT_ARRAY + t
        If p <> 0 Then MemLongLong(Dst + 16) = MemLongLong(p + 40)
        Exit Sub
    End If
    Select Case t
    Case VT_STRING
        MemLongLong(Dst + 8) = OwnText(v)
    Case VT_OBJECT, VT_UNKNOWN
        MemLongLong(Dst + 8) = TakeIn(v)
        t = VT_OBJECT
    Case 0 To 7, 10, 11, VT_DECIMAL, 17, VT_LONGLONG
        MemCopy Dst, Src, 16
        Exit Sub
    ' the types VB has no name for become the next wider one it has
    Case VT_I1
        t = v And 255
        If t > 127 Then t = t - 256
        MemLongLong(Dst + 8) = t And &HFFFF&
        t = 2
    Case VT_UI2
        MemLongLong(Dst + 8) = v And &HFFFF&
        t = 3
    Case VT_INT, VT_HRESULT
        MemLongLong(Dst + 8) = v And &HFFFFFFFF^
        t = 3
    Case VT_UI4, VT_UINT
        MemLongLong(Dst + 8) = v And &HFFFFFFFF^
        t = VT_LONGLONG
    Case VT_UI8
        If v >= 0 Then
            MemLongLong(Dst + 8) = v
            t = VT_LONGLONG
        Else
            MemLongLong(Dst + 8) = v
            t = VT_DECIMAL
        End If
    Case Else
        RaiseNumber 458
    End Select
    MemLongLong(Dst) = t
    Exit Sub
Failed:
    Clear VarPtr(b), 1
    RaisePending
End Sub

' The same for the modules of ActiveX controls (Carriers).
Public Sub ValueIn(ByVal Dst As LongLong, ByVal Src As LongLong)
    Homeward Dst, Src
End Sub

Public Sub ValueOut(ByVal Dst As LongLong, ByVal Src As LongLong)
    Outward Dst, Src
End Sub

Public Sub ValueDrop(ByVal V As LongLong)
    Clear V, 1
End Sub

' Where the object at P starts (0: Nothing).
Private Function StartOf(ByVal P As LongLong) As LongLong
    StartOf = P
    If P = 0 Then Exit Function
    If ObjForeign(P) Then Exit Function
    StartOf = P - MemLongLong(MemLongLong(P) - 8)
End Function

' The object at P as other programs get it, counted (0: Nothing). One of a class that a component shows them is given with the interface
' that its library describes: its numbers for the members are those that they know.
Private Function HandOut(ByVal P As LongLong) As LongLong
    Dim ci As LongLong
    HandOut = StartOf(ObjReal(P))
    If HandOut = 0 Then Exit Function
    If LooksOut <> 0 Then
        If Not ObjForeign(P) Then If ComCall(LooksOut, -1, HandOut, VarPtr(ci)) = 0 And ci <> 0 Then HandOut = ci: Exit Function
    End If
    If ServeObjects <> 0 Or ServeLoop <> 0 Then
        If Not ObjForeign(P) Then
            ci = SeenAs(HandOut)
            If ci <> 0 Then HandOut = FaceNew(HandOut, ci, MemLongLong(ci + 80)): Exit Function
            StrayObjects = 1
        End If
    End If
    If ProjectCarried Then
        ci = Near(HandOut)
        If ci <> 0 Then HandOut = ci: Exit Function
    End If
    ObjAddRef HandOut
End Function

' What other programs see of the class of the object that starts at At (the class info of its interface), 0: a component does not show it.
Private Function SeenAs(ByVal At As LongLong) As LongLong
    Dim ci As LongLong
    ci = MemLongLong(MemLongLong(At) - 16)
    If MemLongLong(ci + 32) = 0 Then Exit Function
    If MemLongLong(ci + 72) <> 0 Then Exit Function
    ci = MemLongLong(ci + 64)
    If MemLongLong(ci + 8) = -3 Then If MemLongLong(ci + 112) <> 0 Then SeenAs = ci
End Function

' The object P that another program gave, counted: when it is one of this program, that itself.
Private Function TakeIn(ByVal P As LongLong) As LongLong
    If P = 0 Then Exit Function
    If ObjForeign(P) Then
        TakeIn = SysComInner(P)
    End If
    If TakeIn = 0 Then TakeIn = P
    ObjAddRef TakeIn
End Function

' N VARIANTs from V on are let go.
Private Sub Clear(ByVal V As LongLong, ByVal N As Long)
    Dim k As Long, hr As Long
    For k = 0 To N - 1
        If MemInteger(V + 24 * k) >= VT_STRING Then hr = VariantClear(V + 24 * k)
        MemLongLong(V + 24 * k) = 0
    Next
End Sub

' ---------------------------------------------------------------- arrays

' A new SAFEARRAY with the elements (of the type T) of the array with the descriptor D; 0 for none.
Private Function NewArray(ByVal D As LongLong, ByVal T As Long) As LongLong
    Dim dims As LongLong, k As LongLong, b As LongLong, cnt As LongLong, lo As LongLong, sa As LongLong, n As LongLong, size As LongLong
    Dim src As LongLong, dst As LongLong, hr As Long, p As LongLong, typed As LongLong
    If D = 0 Then Exit Function
    ' (interfaces of a class of a type library)
    If T = VT_OBJECT Then If MemLongLong(D + 40) <> 0 Then If MemLongLong(MemLongLong(D + 40) + 8) = -2 Then typed = MemLongLong(D + 40) + 64
    dims = MemLongLong(D)
    b = MemAlloc(8 * dims)
    For k = 0 To dims - 1
        cnt = MemLongLong(D + 56 + 16 * k)
        lo = MemLongLong(D + 64 + 16 * k)
        If cnt > 2147483647 Or lo < -2147483648^ Or lo > 2147483647 Then MemFree b: RaiseNumber 6
        MemLong(b + 8 * k) = cnt
        MemLong(b + 8 * k + 4) = lo
    Next
    If typed = 0 Then sa = SafeArrayCreate(T, dims, b) Else sa = SafeArrayCreateEx(T, dims, b, typed)
    MemFree b
    If sa = 0 Then RaiseNumber 7
    On Error GoTo Failed
    n = ArrTotal(D)
    size = MemLongLong(D + 24)
    src = MemLongLong(D + 48)
    dst = MemLongLong(sa + 16)
    Select Case T
    Case VT_STRING
        For k = 0 To n - 1: MemLongLong(dst + 8 * k) = NewText(MemLongLong(src + 8 * k)): Next
    Case VT_OBJECT
        For k = 0 To n - 1
            p = MemLongLong(src + 8 * k)
            If typed = 0 Then
                MemLongLong(dst + 8 * k) = HandOut(p)
            ElseIf p <> 0 Then
                ObjAddRef p
                MemLongLong(dst + 8 * k) = p
            End If
        Next
    Case VT_VARIANT
        For k = 0 To n - 1: Outward dst + 24 * k, src + 24 * k: Next
    Case Else
        If n > 0 Then MemCopy dst, src, n * size
    End Select
    NewArray = sa
    Exit Function
Failed:
    hr = SafeArrayDestroy(sa)
    RaisePending
End Function

' A new array (its descriptor) with the elements of the SAFEARRAY Sa, 0 for none. T is the type of the elements there, and then here.
Private Function OwnArray(ByVal Sa As LongLong, ByRef T As Long) As LongLong
    Dim dims As LongLong, k As LongLong, b As LongLong, d As LongLong, n As LongLong, from As Long, src As LongLong, dst As LongLong
    Dim kind As Long, size As Long, info As LongLong, x As Box, cnt As LongLong, lo As LongLong, was As LongLong, p As LongLong
    from = T
    size = 8
    Select Case from
    Case 2, 11: size = 2
    Case 3, 4, 10: size = 4
    Case 5, 6, 7, VT_LONGLONG
    Case 17: size = 1
    Case VT_DECIMAL: size = 16
    Case VT_STRING: kind = 1
    Case VT_OBJECT, VT_UNKNOWN: kind = 2: info = ObjectInfo(): T = VT_OBJECT
    Case VT_VARIANT: kind = 5: size = 24
    Case VT_INT, VT_HRESULT: size = 4: T = 3
    Case VT_I1: size = 2: T = 2: was = 1
    Case VT_UI2: size = 4: T = 3: was = 2
    Case VT_UI4, VT_UINT: T = VT_LONGLONG: was = 4
    Case VT_UI8: size = 16: T = VT_DECIMAL: was = 8
    Case Else: RaiseNumber 458
    End Select
    If Sa = 0 Then Exit Function
    dims = MemInteger(Sa)
    b = MemAlloc(16 * dims)
    For k = 0 To dims - 1
        p = Sa + 24 + 8 * (dims - 1 - k)            ' (the last dimension is the first there)
        cnt = MemLong(p) And &HFFFFFFFF^
        lo = MemLong(p + 4)
        MemLongLong(b + 16 * k) = lo
        MemLongLong(b + 16 * k + 8) = lo + cnt - 1
    Next
    On Error GoTo NoRoom
    d = ArrNew(dims, size, kind, info, 0, b)
    MemFree b
    On Error GoTo Failed
    n = ArrTotal(d)
    src = MemLongLong(Sa + 16)
    dst = MemLongLong(d + 48)
    If n = 0 Or src = 0 Then OwnArray = d: Exit Function
    If was > 0 Then
        For k = 0 To n - 1
            x.Word = from
            x.Value = 0
            MemCopy VarPtr(x) + 8, src + was * k, was
            Homeward VarPtr(x), VarPtr(x)
            If size = 16 Then MemCopy dst + 16 * k, VarPtr(x), 16: MemInteger(dst + 16 * k) = 0 Else MemCopy dst + size * k, VarPtr(x) + 8, size
        Next
    ElseIf kind = 1 Then
        For k = 0 To n - 1: MemLongLong(dst + 8 * k) = OwnText(MemLongLong(src + 8 * k)): Next
    ElseIf kind = 2 Then
        For k = 0 To n - 1
            MemLongLong(dst + 8 * k) = TakeIn(MemLongLong(src + 8 * k))
        Next
    ElseIf kind = 5 Then
        For k = 0 To n - 1: Homeward dst + 24 * k, src + 24 * k: Next
    Else
        MemCopy dst, src, n * size
    End If
    OwnArray = d
    Exit Function
NoRoom:
    MemFree b
    RaisePending
Failed:
    ArrFree d
    RaisePending
End Function

' The class info of Object, which an array of objects names as its elements' type.
Private Function ObjectInfo() As LongLong
    Dim a() As Object, v As Variant
    ReDim a(0 To 0)
    v = a
    ObjectInfo = MemLongLong(VarPtr(v) + 16)
End Function

' ---------------------------------------------------------------- arguments that go out

' V becomes the VARIANT for the argument A (0: left out); Side is a place beside it. ByValue: of a variable the value, not the variable.
Private Sub ArgOut(ByVal A As LongLong, ByVal V As LongLong, ByVal Side As LongLong, ByVal ByValue As Boolean)
    Dim t As Long, at As LongLong, b As Box, p As LongLong
    If A = 0 Then
        MemLongLong(V) = VT_ERROR
        MemLongLong(V + 8) = &H80020004^ And &HFFFFFFFF^
        Exit Sub
    End If
    t = MemInteger(A) And &H7FFF&
    If (t And VT_BYREF) = 0 Then Outward V, A: Exit Sub
    If ByValue Then Outward V, VarView(A, VarPtr(b)): Exit Sub
    t = t - VT_BYREF
    at = MemLongLong(A + 8)
    Select Case t
    Case VT_VARIANT
        ' what is out there already, to see whether it was changed: ArgBack
        Outward Side, at
        MemLongLong(V + 16) = MemLongLong(Side + 8)
    Case VT_STRING
        MemLongLong(Side) = NewText(MemLongLong(at))
    Case VT_OBJECT
        If ProjectCarried Then p = Near(MemLongLong(at))
        If p <> 0 Then
            MemLongLong(Side) = p             ' (the other thread's goes as this one's)
        ElseIf MemLongLong(MemLongLong(A + 16) + 8) = -1 And ServeObjects = 0 Then
            Side = at                    ' As Object: the variable itself
        Else
            MemLongLong(Side) = HandOut(MemLongLong(at))
        End If
    Case VT_RECORD, VT_LONG128
        RaiseNumber 458
    Case Is >= VT_ARRAY
        If t - VT_ARRAY = VT_RECORD Or t - VT_ARRAY = VT_LONG128 Then RaiseNumber 458
        MemLongLong(Side) = NewArray(MemLongLong(at), t - VT_ARRAY)
    Case Else
        Side = at                        ' a number: the variable itself
    End Select
    MemLongLong(V + 8) = Side
    MemLongLong(V) = VT_BYREF + t
End Sub

' After the call: what the callee left beside the argument goes into the variable.
Private Sub ArgBack(ByVal A As LongLong, ByVal V As LongLong, ByVal Side As LongLong)
    Dim t As Long, at As LongLong, b As Box, old As LongLong, d As LongLong, w As Long
    If A = 0 Then Exit Sub
    t = MemInteger(A) And &H7FFF&
    If (t And VT_BYREF) = 0 Then Exit Sub
    t = t - VT_BYREF
    at = MemLongLong(A + 8)
    Select Case t
    Case VT_VARIANT
        w = MemInteger(Side) And &H7FFF&
        If w = (MemInteger(at) And &H7FFF&) And w < VT_ARRAY Then
            If w <> VT_STRING Then
                If w < VT_VARIANT And MemLongLong(Side + 8) = MemLongLong(V + 16) Then Exit Sub
            ElseIf SameText(MemLongLong(at + 8), MemLongLong(Side + 8)) Then
                Exit Sub
            End If
        End If
        Homeward VarPtr(b), Side
        VarMove at, VarPtr(b)
    Case VT_STRING
        old = MemLongLong(at)
        If SameText(old, MemLongLong(Side)) Then Exit Sub
        If MemLongLong(Side) = 0 Then MemLongLong(at) = 0 Else MemLongLong(at) = OwnText(MemLongLong(Side))
        StrFree old
    Case VT_OBJECT
        If MemLongLong(V + 8) = at Then Exit Sub
        If MemLongLong(Side) = StartOf(MemLongLong(at)) Then Exit Sub
        If ProjectCarried Then If MemLongLong(Side) <> 0 And MemLongLong(at) <> 0 Then If ObjForeign(MemLongLong(at)) Then If SysComSame(MemLongLong(Side), MemLongLong(at)) Then Exit Sub
        old = TakeIn(MemLongLong(Side))
        If old = StartOf(MemLongLong(at)) Then ObjReleaseSome old: Exit Sub
        ObjReleaseSome MemLongLong(Side)
        MemLongLong(Side) = old
        b.Word = VT_OBJECT
        b.Value = MemLongLong(Side)
        MemLongLong(Side) = 0
        VarPutObject at, VT_OBJECT, MemLongLong(A + 16), VarPtr(b)
    Case Is >= VT_ARRAY
        w = t - VT_ARRAY
        d = OwnArray(MemLongLong(Side), w)
        If w <> t - VT_ARRAY Then ArrFree d: RaiseNumber 13
        If w = VT_OBJECT Then d = OfClass(d, MemLongLong(A + 16))
        ArrayInto at, d
    End Select
End Sub

' The argument V of a call of Obj, made by ArgOut with its Side. A Scripting.Dictionary keeps an object as it gets it, and other threads can get it from there: one of
' another program goes as the one of no thread (Runtime.ObjFree). Every other component gets the thread's own, which it can call.
Private Sub ArgKept(ByVal Obj As LongLong, ByVal V As LongLong, ByVal Side As LongLong)
    Dim at As LongLong, t As Long, g As Guid, q As LongLong
    If CrossProc = 0 Then Exit Sub
    t = MemInteger(V) And &H7FFF&
    Select Case t
    Case VT_OBJECT: at = V + 8
    Case VT_BYREF + VT_VARIANT: If MemInteger(Side) = VT_OBJECT Then at = Side + 8
    Case VT_BYREF + VT_OBJECT: at = MemLongLong(V + 8)
    End Select
    If at = 0 Then Exit Sub
    If MemLongLong(at) = 0 Then Exit Sub
    If Not ObjForeign(MemLongLong(at)) Then Exit Sub
    g.Lo = &H11CF97E142C642C1^: g.Hi = &H6FE06324A0008F97^                  ' IDictionary
    If ComCall(Obj, 0, VarPtr(g), VarPtr(q)) < 0 Then Exit Sub
    ObjRelease q
    If t = VT_BYREF + VT_OBJECT And at <> Side Then
        ' (the variable itself stays as it is)
        MemLongLong(Side) = MemLongLong(at)
        at = Side
        ObjAddRef MemLongLong(at)
        MemLongLong(V + 8) = at
    End If
    ObjFree at, 0
    If t = VT_BYREF + VT_VARIANT Then MemLongLong(V + 16) = MemLongLong(at)
End Sub

' The same for the N arguments that ComArg made at F.
Public Sub ComKept(ByVal Obj As LongLong, ByVal F As LongLong, ByVal N As Long)
    Dim k As Long
    For k = 0 To N - 1
        ArgKept Obj, F + 80 * k + 24, F + 80 * k + 48
    Next
End Sub

Private Sub ObjReleaseSome(ByVal P As LongLong)
    If P <> 0 Then ObjRelease P
End Sub

' The new array D of objects as one for the elements that Info tells of (error 13 when an object is of another class).
Private Function OfClass(ByVal D As LongLong, ByVal Info As LongLong) As LongLong
    OfClass = D
    If D = 0 Or Info = 0 Or Info = ObjectInfo() Then Exit Function
    On Error GoTo Failed
    OfClass = CastObjects(D, Info)
    ArrFree D
    Exit Function
Failed:
    ArrFree D
    RaisePending
End Function

' The array variable at At gets the elements of D (a new array); with the same bounds it stays where it is.
Private Sub ArrayInto(ByVal At As LongLong, ByVal D As LongLong)
    Dim old As LongLong, k As LongLong, same As Boolean, t As LongLong
    old = MemLongLong(At)
    If old <> 0 And D <> 0 Then
        same = (MemLongLong(old) = MemLongLong(D))
        If same Then
            For k = 0 To 2 * MemLongLong(D) - 1
                If MemLongLong(old + 56 + 8 * k) <> MemLongLong(D + 56 + 8 * k) Then same = False
            Next
        End If
    End If
    If same Then
        ' only the elements change places
        t = ArrTotal(D) * MemLongLong(D + 24) \ 8
        If t * 8 < ArrTotal(D) * MemLongLong(D + 24) Then
            MemCopy MemLongLong(old + 48), MemLongLong(D + 48), ArrTotal(D) * MemLongLong(D + 24)
        Else
            For k = 0 To t - 1
                same = SwapWords(MemLongLong(old + 48) + 8 * k, MemLongLong(D + 48) + 8 * k)
            Next
        End If
        ArrFree D
        Exit Sub
    End If
    If old <> 0 Then
        If (MemLongLong(old + 8) And 1) <> 0 Or MemLongLong(old + 16) <> 0 Then ArrFree D: RaiseNumber 10
    End If
    MemLongLong(At) = D
    ArrFree old
End Sub

Private Function SwapWords(ByVal A As LongLong, ByVal B As LongLong) As Boolean
    Dim t As LongLong
    t = MemLongLong(A)
    MemLongLong(A) = MemLongLong(B)
    MemLongLong(B) = t
End Function

' What is beside N arguments from V on is let go.
Private Sub ClearSides(ByVal V As LongLong, ByVal Sides As LongLong, ByVal N As Long)
    Dim k As Long, t As Long, s As LongLong, hr As Long
    For k = 0 To N - 1
        t = MemInteger(V + 24 * k) And &H7FFF&
        s = Sides + 24 * k
        If (t And VT_BYREF) <> 0 Then
            If MemLongLong(V + 24 * k + 8) = s Then
                t = t - VT_BYREF
                If t = VT_VARIANT Then
                    Clear s, 1
                ElseIf t = VT_STRING Then
                    SysFreeString MemLongLong(s)
                ElseIf t = VT_OBJECT Then
                    If MemLongLong(s) <> 0 Then ObjRelease MemLongLong(s)
                ElseIf MemLongLong(s) <> 0 Then
                    hr = SafeArrayDestroy(MemLongLong(s))
                End If
            End If
            MemLongLong(V + 24 * k) = 0
        End If
    Next
    Clear V, N
End Sub

' ---------------------------------------------------------------- calls

' The object P, which another thread got from COM, as one that this thread may use, counted. 0: P is one already.
Private Function Near(ByVal P As LongLong) As LongLong
    Dim g As Guid, hr As Long
    If P = 0 Or CrossProc = 0 Then Exit Function
    If Not ObjForeign(P) Then Exit Function
    g.Hi = IID_TAIL
    hr = ComCall(P, 0, VarPtr(g), VarPtr(Near))
    If hr >= 0 Then ObjRelease Near: Near = 0: Exit Function
    Near = 0
    If hr <> RPC_E_WRONG_THREAD Then Exit Function
    g.Lo = IID_DISPATCH
    If ComCall(CrossProc, -1, CROSS_NEAR, P, VarPtr(g), VarPtr(Near)) >= 0 Then Exit Function
    g.Lo = 0
    If ComCall(CrossProc, -1, CROSS_NEAR, P, VarPtr(g), VarPtr(Near)) < 0 Then Near = 0
End Function

' For a member that COM refused to call from this thread (ComTypes.WriteBody): the object P as its interface Iid, counted, one that this thread may use; 0 for
' Nothing. Adds one at Crossed when it had to come from another thread.
Public Function ComNear(ByVal P As LongLong, ByVal IidLo As LongLong, ByVal IidHi As LongLong, ByVal Crossed As LongLong) As LongLong
    Dim g As Guid, hr As Long
    If P = 0 Then Exit Function
    g.Lo = IidLo: g.Hi = IidHi
    hr = ComCall(P, 0, VarPtr(g), VarPtr(ComNear))
    If hr >= 0 Then Exit Function
    If hr = RPC_E_WRONG_THREAD And CrossProc <> 0 Then
        If ComCall(CrossProc, -1, CROSS_NEAR, P, VarPtr(g), VarPtr(ComNear)) >= 0 Then MemLongLong(Crossed) = MemLongLong(Crossed) + 1: Exit Function
    End If
    ObjAddRef P
    ComNear = P
End Function

' Releases the N objects at At (0: none).
Public Sub ComFar(ByVal At As LongLong, ByVal N As Long)
    Dim k As Long
    For k = 0 To N - 1
        If MemLongLong(At + 8 * k) <> 0 Then ObjRelease MemLongLong(At + 8 * k)
    Next
End Sub

' The object's IDispatch, counted; error 438 when it has none (an object that cannot be called by name).
Private Function DispatchOf(ByVal Obj As LongLong) As LongLong
    Dim g As Guid, hr As Long
    g.Lo = IID_DISPATCH: g.Hi = IID_TAIL
    If ProjectCarried Then
        hr = ComCall(Obj, 0, VarPtr(g), VarPtr(DispatchOf))
        If hr = RPC_E_WRONG_THREAD And CrossProc <> 0 Then hr = ComCall(CrossProc, -1, CROSS_NEAR, Obj, VarPtr(g), VarPtr(DispatchOf))
        If hr = RPC_E_WRONG_THREAD Then Fail hr, 0
        If hr < 0 Then RaiseNumber 438
        Exit Function
    End If
    If ComCall(Obj, 0, VarPtr(g), VarPtr(DispatchOf)) < 0 Then RaiseNumber 438
End Function

' Obj.Name(Args) as Late.LateCall (Names: the names as they are written).
Public Sub SysComCall(ByVal Obj As LongLong, ByVal Name As LongLong, ByVal Kind As Long, ByVal Args As LongLong, ByVal Count As Long, _
    ByVal Names As LongLong, ByVal NameCount As Long, ByVal Out As LongLong)
    Dim disp As LongLong, g As Guid, list As LongLong, ids As LongLong, k As Long, hr As Long, one As Box, oneId As Box
    disp = DispatchOf(Obj)
    On Error GoTo Failed
    If StrLenB(Name) = 0 Then
        If NameCount > 0 Then RaiseNumber 446
        Invoke disp, 0, Kind, Args, Count, 0, 0, Out
    ElseIf NameCount = 0 Then
        one.Word = Name
        hr = ComCall(disp, 5, VarPtr(g), VarPtr(one), 1, SysTextLcid(), VarPtr(oneId))
        If hr < 0 Then Fail hr, 0
        Invoke disp, MemLong(VarPtr(oneId)), Kind, Args, Count, 0, 0, Out
    Else
        list = MemAlloc(12 * CLngLng(NameCount + 1))
        ids = list + 8 * CLngLng(NameCount + 1)
        MemLongLong(list) = Name
        For k = 1 To NameCount
            MemLongLong(list + 8 * k) = MemLongLong(Names + 8 * (k - 1))
        Next
        hr = ComCall(disp, 5, VarPtr(g), list, NameCount + 1, SysTextLcid(), ids)
        If hr < 0 Then
            ' (the member's name is right when it is an argument's that is wrong)
            If hr = DISP_E_UNKNOWNNAME And MemLong(ids) <> -1 Then RaiseNumber 448
            Fail hr, 0
        End If
        Invoke disp, MemLong(ids), Kind, Args, Count, ids + 4, NameCount, Out
        MemFree list
        list = 0
    End If
    ObjRelease disp
    Exit Sub
Failed:
    If list <> 0 Then MemFree list
    ObjRelease disp
    RaisePending
End Sub

' The default member of Obj.
Public Sub SysComDefault(ByVal Obj As LongLong, ByVal Kind As Long, ByVal Args As LongLong, ByVal Count As Long, ByVal NameCount As Long, _
    ByVal Out As LongLong)
    Dim disp As LongLong
    If NameCount > 0 Then RaiseNumber 446
    disp = DispatchOf(Obj)
    On Error GoTo Failed
    Invoke disp, 0, Kind, Args, Count, 0, 0, Out
    ObjRelease disp
    Exit Sub
Failed:
    ObjRelease disp
    RaisePending
End Sub

' Member Id of Disp. Count arguments at Args (for a Let or Set the value comes after them), the last NameCount with the numbers
' at Ids. Out (which holds nothing) gets the result.
Private Sub Invoke(ByVal Disp As LongLong, ByVal Id As Long, ByVal Kind As Long, ByVal Args As LongLong, ByVal Count As Long, _
    ByVal Ids As LongLong, ByVal NameCount As Long, ByVal Out As LongLong)
    Dim small As Few, room As LongLong, side As LongLong, big As LongLong, n As Long, k As Long, p As Call1, g As Guid, e As Trouble
    Dim res As Box, hr As Long, put As Long, idRoom As Few, argAt As LongLong, resAt As LongLong, flags As Long, t As Box, own As LongLong
    flags = Kind And 15
    n = Count
    If (flags And (LK_LET Or LK_SET)) <> 0 Then put = 1: n = n + 1
    room = VarPtr(small)
    If n > 8 Then
        big = MemAlloc(48 * CLngLng(n))
        room = big
    End If
    side = room + 24 * n
    On Error GoTo Failed
    If put <> 0 And flags = LK_SET Then
        ' (a Set of something that is no object)
        argAt = MemLongLong(Args + 8 * Count)
        If (MemInteger(argAt) And &H7FFF&) <> VT_OBJECT Then RaiseNumber 424
    End If
    For k = 0 To n - 1
        ArgOut MemLongLong(Args + 8 * k), room + 24 * (n - 1 - k), side + 24 * (n - 1 - k), k = Count
        If ProjectCarried Then ArgKept Disp, room + 24 * (n - 1 - k), side + 24 * (n - 1 - k)
    Next
    If NameCount + put > 0 Then
        ' the numbers of the named ones, the last first, as the arguments are; the value has one too
        If NameCount + put > 90 Then RaiseNumber 446
        If put <> 0 Then MemLong(VarPtr(idRoom)) = DISPID_PROPERTYPUT
        For k = 0 To NameCount - 1
            MemLong(VarPtr(idRoom) + 4 * (put + k)) = MemLong(Ids + 4 * (NameCount - 1 - k))
        Next
        p.Ids = VarPtr(idRoom)
    End If
    If n > 0 Then p.Args = room
    MemLong(VarPtr(p) + 16) = n
    MemLong(VarPtr(p) + 20) = NameCount + put
    If put = 0 And flags <> LK_METHOD Then resAt = VarPtr(res)
    If (Kind And LK_BYNAME) <> 0 And put = 0 Then resAt = VarPtr(res)
    hr = ComCall(Disp, 6, Id, VarPtr(g), SysTextLcid(), flags, VarPtr(p), resAt, VarPtr(e), VarPtr(argAt))
    If ProjectCarried Then
        ' (ComById has the object as it is in the variable)
        If hr = RPC_E_WRONG_THREAD Then
            own = Near(Disp)
            If own <> 0 Then hr = ComCall(own, 6, Id, VarPtr(g), SysTextLcid(), flags, VarPtr(p), resAt, VarPtr(e), VarPtr(argAt)): ObjRelease own
        End If
    End If
    If hr = DISP_E_MEMBERNOTFOUND And (Kind And LK_BYNAME) <> 0 And resAt <> 0 Then
        ' some objects refuse a place for the result of what gives none
        hr = ComCall(Disp, 6, Id, VarPtr(g), SysTextLcid(), flags, VarPtr(p), 0, VarPtr(e), VarPtr(argAt))
    End If
    If hr < 0 Then
        If flags = LK_LET And (Kind And LK_BYNAME) = 0 And Count > 0 And (hr = DISP_E_MEMBERNOTFOUND Or hr = DISP_E_BADPARAMCOUNT) Then
            ' no Let: what the member gives is an object, whose default member gets the value
            Invoke Disp, Id, LK_READ, Args, Count, Ids, NameCount, VarPtr(t)
            If (MemInteger(VarPtr(t)) And &H7FFF&) <> VT_OBJECT Then RaiseNumber 451
            If t.Value = 0 Then RaiseNumber 438
            VarDefaultLet t.Value, MemLongLong(Args + 8 * Count)
            VarFree VarPtr(t)
        Else
            Fail hr, VarPtr(e)
        End If
    Else
        For k = 0 To Count - 1
            ArgBack MemLongLong(Args + 8 * k), room + 24 * (n - 1 - k), side + 24 * (n - 1 - k)
        Next
        If resAt <> 0 Then
            Homeward Out, resAt
            Clear resAt, 1
        End If
    End If
    ClearSides room, side, n
    If big <> 0 Then MemFree big
    Exit Sub
Failed:
    VarFree VarPtr(t)
    Clear VarPtr(res), 1
    ClearSides room, side, n
    If big <> 0 Then MemFree big
    RaisePending
End Sub

' ---------------------------------------------------------------- errors

' The error Hr of a COM call; E, when not 0, is what the callee says about it (which is freed).
Private Sub Fail(ByVal Hr As Long, ByVal E As LongLong)
    Dim s As String, d As String, h As String, x As Long, code As Long, n As Long, told As Boolean
    code = Hr
    If Hr = DISP_E_EXCEPTION And E <> 0 Then
        If MemLongLong(E + 48) <> 0 Then n = ComCall(MemLongLong(E + 48), -1, E)
        code = MemLong(E + 56)
        If code = 0 Then code = &H800A0000 Or (MemInteger(E) And &HFFFF&)
        If MemLongLong(E + 8) <> 0 Then s = StrTake(OwnText(MemLongLong(E + 8)))
        If MemLongLong(E + 16) <> 0 Then d = StrTake(OwnText(MemLongLong(E + 16)))
        If MemLongLong(E + 24) <> 0 Then h = StrTake(OwnText(MemLongLong(E + 24)))
        x = MemLong(E + 32)
        For n = 8 To 24 Step 8
            SysFreeString MemLongLong(E + n)
            MemLongLong(E + n) = 0
        Next
        told = (d <> "")
    End If
    ' with its own text an error keeps its own number
    If told And (code And &H1FFF0000) <> &HA0000 Then n = code Else n = NumberOf(code)
    If Not told And n < 0 Then
        d = OleErrorText(n)
        If d = "" Then d = "Automation error"
        told = True
    End If
    ErrClear
    ErrRaise n, s, d, h, x, told, x <> 0
End Sub

' VB's number for an HRESULT: 1 to 65535, or the HRESULT itself (vb6-RE/sections/3-variant.md 0.2).
Private Function NumberOf(ByVal Hr As Long) As Long
    If (Hr And &H1FFF0000) = &HA0000 Then
        NumberOf = Hr And &HFFFF&
        If NumberOf = 0 Then NumberOf = Hr
        Exit Function
    End If
    NumberOf = Hr
    Select Case Hr
    Case &H80004001: NumberOf = 445
    Case &H80004002: NumberOf = 430
    Case &H80004004: NumberOf = 287
    Case &H80020001, &H80020003, &H80020006: NumberOf = 438
    Case &H80020004: NumberOf = 448
    Case &H80020005, &H80028CA0: NumberOf = 13
    Case &H80020007: NumberOf = 446
    Case &H80020008: NumberOf = 458
    Case &H8002000A: NumberOf = 6
    Case &H8002000B, &H80028CA1: NumberOf = 9
    Case &H8002000C: NumberOf = 447
    Case &H8002000D: NumberOf = 10
    Case &H8002000E: NumberOf = 450
    Case &H8002000F: NumberOf = 449
    Case &H80020011: NumberOf = 451
    Case &H80020012: NumberOf = 11
    Case &H80028017: NumberOf = 461
    Case &H8002802F: NumberOf = 453
    Case &H80028CA2, &H80030103: NumberOf = 57
    Case &H80028CA3: NumberOf = 322
    Case &H80029C4A: NumberOf = 48
    Case &H80030002, &H800401E6, &H800401EA: NumberOf = 432
    Case &H80030003: NumberOf = 76
    Case &H80030004, &H80030012: NumberOf = 67
    Case &H80030005, &H80030013, &H80030021, &H80030100, &H80030101, &H80070005: NumberOf = 70
    Case &H80030008, &H8007000E: NumberOf = 7
    Case &H80030020: NumberOf = 75
    Case &H80030050: NumberOf = 58
    Case &H80030070: NumberOf = 61
    Case &H800300FC: NumberOf = 53
    Case &H80040112, &H80040154, &H800401E3, &H800401F3, &H800401F5, &H800401FE, &H80080005: NumberOf = 429
    Case &H80070057: NumberOf = 5
    Case &H800706BA: NumberOf = 462
    End Select
End Function

' ---------------------------------------------------------------- classes of type libraries
' What the members that the compiler writes for them use (compiler/ComTypes.cls). An argument that the other side sees in another form has
' an entry of 80 bytes in the member's own room: at +0 the variable it goes back to as a reference (a Variant), at +24 the VARIANT for it, at
' +48 the place beside that, and at +72 what the object is given.

' The object P as interface Iid, counted; 0 when it has none.
Public Function SysComQuery(ByVal P As LongLong, ByVal Iid As LongLong) As LongLong
    If [@Others](0) Then Exit Function
    If ProjectCarried Then
        Dim hr As Long
        hr = ComCall(P, 0, Iid, VarPtr(SysComQuery))
        If hr = RPC_E_WRONG_THREAD And CrossProc <> 0 Then hr = ComCall(CrossProc, -1, CROSS_NEAR, P, Iid, VarPtr(SysComQuery))
        If hr < 0 Then SysComQuery = 0
        Exit Function
    End If
    If ComCall(P, 0, Iid, VarPtr(SysComQuery)) < 0 Then SysComQuery = 0
End Function

Private Function OleNew(ByVal Clsid As LongLong, ByVal File As String, ByRef Hr As Long, Optional ByVal Key As String) As LongLong
    OleStart
    Hr = &H80040154
    If File <> "" Then Hr = Beside(File, "", Clsid, OleNew, True, Key)
    If Hr = &H80040154 Then Hr = KnownNew(Clsid, OleNew, Key)
    ' (one that UBE did not make goes without the registry too, when Windows does not know it)
    If Hr = &H80040154 And File <> "" Then Hr = Beside(File, "", Clsid, OleNew, False, Key)
    If Hr < 0 Then OleNew = 0
End Function

' One that the system knows, with its license key where that is needed.
Private Function KnownNew(ByVal Clsid As LongLong, ByRef Obj As LongLong, ByVal Key As String) As Long
    Dim g As Guid, fac As LongLong
    g.Hi = IID_TAIL
    If Key <> "" Then
        g.Lo = 1
        If OleFactory(Clsid, VarPtr(g), VarPtr(fac)) >= 0 Then
            g.Lo = 0
            KnownNew = MadeBy(fac, Key, VarPtr(g), Obj)
            ObjRelease fac
            Exit Function
        End If
    End If
    KnownNew = OleCreate(Clsid, VarPtr(Obj))
End Function

' What the class factory Fac makes, with the key when it knows of keys.
Private Function MadeBy(ByVal Fac As LongLong, ByVal Key As String, ByVal Iid As LongLong, ByRef Obj As LongLong) As Long
    Dim g As Guid, f As LongLong, b As LongLong
    If Key <> "" Then
        g.Lo = &H101ABAB4B196B28F^: g.Hi = &H071D3400AA009CB6^      ' IClassFactory2
        f = SysComQuery(Fac, VarPtr(g))
    End If
    If f = 0 Then MadeBy = ComCall(Fac, 3, 0, Iid, VarPtr(Obj)): Exit Function
    b = SysAllocStringByteLen(StrPtr(Key), LenB(Key))
    MadeBy = ComCall(f, 7, 0, 0, Iid, b, VarPtr(Obj))
    SysFreeString b
    ObjRelease f
End Function

' For the Licenses collection and Controls.Add: the class factory of the class called Class as the interface that knows of license keys.
' False: there is no such class; Fac 0: it needs no key.
Private Function LicenseMaker(ByVal Class As String, ByRef Fac As LongLong) As Boolean
    Dim h As LongLong, f As LongLong, id As Guid, g As Guid
    OleStart
    g.Lo = &H101ABAB4B196B28F^: g.Hi = &H071D3400AA009CB6^
    If InStr(Class, ".") > 1 Then h = OleOpen(Left$(Class, InStr(Class, ".") - 1) & ".ocx")
    If h <> 0 Then f = SysProcAddress(h, "UbeClassId", 0)
    If f <> 0 Then
        If ComCall(f, -1, StrPtr(Class), VarPtr(id)) = 0 Then
            LicenseMaker = True
            f = SysProcAddress(h, "DllGetClassObject", 0)
            If ComCall(f, -1, VarPtr(id), VarPtr(g), VarPtr(Fac)) < 0 Then Fac = 0
            Exit Function
        End If
    End If
    If OleClassId(Class, VarPtr(id)) < 0 Then Exit Function
    LicenseMaker = True
    If OleFactory(VarPtr(id), VarPtr(g), VarPtr(Fac)) < 0 Then Fac = 0
End Function

' Key, when it is "", gets the license key of the class called Class, if this PC has that. False: there is no such class.
Public Function SysComKey(ByVal Class As String, ByRef Key As String) As Boolean
    Dim f As LongLong, b As LongLong
    SysComKey = LicenseMaker(Class, f)
    If f = 0 Then Exit Function
    If Key = "" Then If ComCall(f, 6, 0, VarPtr(b)) >= 0 And b <> 0 Then Key = StrTake(OwnText(b)): SysFreeString b
    ObjRelease f
End Function

' A new ActiveX control, counted, that is not told to start afresh: of the class Clsid and with the library File, or (Clsid 0) called Class.
' Key: its license key. 0: there is none, Hr says why.
Public Function SysComRaw(ByVal Class As String, ByVal Clsid As LongLong, ByVal File As String, ByRef Hr As Long, Optional ByVal Key As String) As LongLong
    Dim id As Guid
    If Clsid <> 0 Then SysComRaw = OleNew(Clsid, File, Hr, Key): Exit Function
    OleStart
    Hr = &H80040154
    If InStr(Class, ".") > 1 Then Hr = Beside(Left$(Class, InStr(Class, ".") - 1) & ".ocx", Class, 0, SysComRaw, True, Key)
    If Hr <> &H80040154 Then Exit Function
    Hr = OleClassId(Class, VarPtr(id))
    If Hr >= 0 Then Hr = KnownNew(VarPtr(id), SysComRaw, Key)
    If Hr < 0 Then SysComRaw = 0
End Function

' There is a class called Class; Id gets its CLSID, or nothing when it is one of a file beside the program.
Public Function SysComHas(ByVal Class As String, ByVal Id As LongLong) As Boolean
    Dim h As LongLong, f As LongLong
    OleStart
    If InStr(Class, ".") > 1 Then
        h = OleOpen(Left$(Class, InStr(Class, ".") - 1) & ".ocx")
        If h <> 0 Then f = SysProcAddress(h, "UbeClassId", 0)
        If f <> 0 Then If ComCall(f, -1, StrPtr(Class), Id) = 0 Then SysComHas = True: Exit Function
    End If
    SysComHas = OleClassId(Class, Id) >= 0
End Function

' UBE made the object Obj of another program or library.
Public Function SysComIsOurs(ByVal Obj As LongLong) As Boolean
    Dim s As String
    SysComIsOurs = AskedName(Obj, s)
End Function

' A new object of the class Clsid as interface Iid, counted. File (a String): the name of the class's library.
Public Function SysComNew(ByVal Clsid As LongLong, ByVal Iid As LongLong, ByVal File As LongLong) As LongLong
    Dim p As LongLong, hr As Long
    p = OleNew(Clsid, StrTake(StrCopy(File)), hr)
    If hr < 0 Then Fail hr, 0
    MakeReady p
    hr = ComCall(p, 0, Iid, VarPtr(SysComNew))
    ObjRelease p
    If hr < 0 Then Fail hr, 0
End Function

' The same of an ActiveX EXE whose file is beside the program.
Private Function BesideProgram(ByVal File As String, ByVal Class As String, ByVal Clsid As LongLong, ByRef Obj As LongLong) As Long
    Dim g As Guid, fac As LongLong, k As Long
    For k = 1 To 3
        BesideProgram = OleServer(File, Class, Clsid, fac)
        If BesideProgram < 0 Then Exit Function
        g.Hi = IID_TAIL
        BesideProgram = ComCall(fac, 3, 0, VarPtr(g), VarPtr(Obj))
        ObjRelease fac
        If Not ComIsGone(BesideProgram) Then Exit Function
    Next
End Function

' A call gave Hr because the program that it was for was ending or is gone: it has done nothing of it.
Public Function ComIsGone(ByVal Hr As Long) As Boolean
    Select Case Hr
    ' CO_E_SERVER_STOPPING, RPC_E_DISCONNECTED, RPC_E_SERVER_DIED_DNE, CO_E_OBJNOTCONNECTED, RPC_S_SERVER_UNAVAILABLE, RPC_S_CALL_FAILED_DNE
    Case &H80080008, &H80010108, &H80010012, &H800401FD, &H800706BA, &H800706BF: ComIsGone = True
    End Select
End Function

' A new object of a component whose file File is beside the program: of the class Clsid, or (OnlyOwn) of that called Class. The HRESULT; that of
' a class which is not registered when there is no such file. OnlyOwn: only a component that UBE made.
Private Function Beside(ByVal File As String, ByVal Class As String, ByVal Clsid As LongLong, ByRef Obj As LongLong, ByVal OnlyOwn As Boolean, _
    Optional ByVal Key As String) As Long
    Dim h As LongLong, f As LongLong, id As Guid, g As Guid, fac As LongLong
    Beside = &H80040154
    If LCase$(Right$(File, 4)) = ".exe" Then
        If OnlyOwn Then Beside = BesideProgram(File, Class, Clsid, Obj)
        Exit Function
    End If
    h = OleOpen(File)
    If h = 0 Then Exit Function
    If OnlyOwn Then
        f = SysProcAddress(h, "UbeClassId", 0)
        If f = 0 Then Exit Function
        If Class <> "" Then
            If ComCall(f, -1, StrPtr(Class), VarPtr(id)) <> 0 Then Exit Function
            Clsid = VarPtr(id)
        End If
    End If
    f = SysProcAddress(h, "DllGetClassObject", 0)
    If f = 0 Then Exit Function
    g.Lo = 1: g.Hi = IID_TAIL
    If ComCall(f, -1, Clsid, VarPtr(g), VarPtr(fac)) < 0 Then Exit Function
    g.Lo = 0
    Beside = MadeBy(fac, Key, VarPtr(g), Obj)
    ObjRelease fac
End Function

' Entry I at F for an argument. Kind 1: the String P by value; 2: the String variable at P; 3: the Variant at P by value; 4: the Variant
' variable at P; 5: the object P by value, as others see it; 6: the String P as text in the ANSI code page (Linux: UTF-8). 16 more: the object only writes it.
Public Sub ComArg(ByVal F As LongLong, ByVal I As Long, ByVal Kind As Long, ByVal P As LongLong)
    Dim e As LongLong, b As Box, n As LongLong, k As Long
    e = F + 80 * I
    On Error GoTo Failed
    k = Kind And 15
    If k = 4 Then
        ' (a parameter that stands for a variable of a type: the object gets a VARIANT that refers to it)
        If (MemInteger(P) And VT_BYREF) <> 0 Then
            MemCopy e, P, 24
            ArgOut e, e + 24, e + 48, False
            MemLongLong(e + 72) = e + 24
            Exit Sub
        End If
    End If
    Select Case k
    Case 1
        b.Word = VT_STRING
        b.Value = P
        Outward e + 24, VarPtr(b)
    Case 5
        If P = 0 Then Exit Sub
        b.Word = VT_OBJECT
        b.Value = P
        Outward e + 24, VarPtr(b)
    Case 2, 4
        If k = 2 Then k = VT_STRING Else k = VT_VARIANT
        MemLongLong(e) = VT_BYREF + k
        MemLongLong(e + 8) = P
        If Kind >= 16 Then
            MemLongLong(e + 24) = VT_BYREF + k
            MemLongLong(e + 32) = e + 48
        Else
            ArgOut e, e + 24, e + 48, False
        End If
    Case 3
        ArgOut P, e + 24, e + 48, True
        MemLongLong(e + 72) = e + 24
        Exit Sub
    Case 6
        If P = 0 Then Exit Sub
        n = SysNarrowEncode(P, StrLenB(P) \ 2, 0, 0)
        MemLongLong(e + 16) = MemAlloc(n + 1)
        n = SysNarrowEncode(P, StrLenB(P) \ 2, MemLongLong(e + 16), n)
        MemLongLong(e + 72) = MemLongLong(e + 16)
        Exit Sub
    End Select
    MemLongLong(e + 72) = MemLongLong(e + 32)
    Exit Sub
Failed:
    ComClear F, I + 1
    RaisePending
End Sub

' The same for the array variable A: the object gets the address of a SAFEARRAY, with Level 1 the address of a place that holds it.
Public Sub ComArray(ByVal F As LongLong, ByVal I As Long, ByVal Level As Long, ByRef A As Variant)
    Dim e As LongLong
    e = F + 80 * I
    On Error GoTo Failed
    MemCopy e, VarPtr(A), 24
    ArgOut e, e + 24, e + 48, False
    MemLongLong(e + 72) = MemLongLong(e + 32)
    If Level = 0 Then MemLongLong(e + 72) = MemLongLong(MemLongLong(e + 32))
    Exit Sub
Failed:
    ComClear F, I + 1
    RaisePending
End Sub

' The descriptor of the array that the Variant at V holds or refers to.
Private Function ArrayOf(ByVal V As LongLong) As LongLong
    ArrayOf = MemLongLong(V + 8)
    If (MemInteger(V) And VT_BYREF) <> 0 Then ArrayOf = MemLongLong(ArrayOf)
End Function

' The same for a ParamArray: the values of its elements.
Public Sub ComRest(ByVal F As LongLong, ByVal I As Long, ByVal Level As Long, ByRef A As Variant)
    Dim e As LongLong, d As LongLong, n As LongLong, k As LongLong, sa As LongLong, bound As LongLong, b As Box, src As LongLong
    e = F + 80 * I
    On Error GoTo Failed
    d = ArrayOf(VarPtr(A))
    n = ArrTotal(d)
    If n > 2147483647 Then RaiseNumber 6
    bound = n
    sa = SafeArrayCreate(VT_VARIANT, 1, VarPtr(bound))
    If sa = 0 Then RaiseNumber 7
    MemLongLong(e + 48) = sa
    MemLongLong(e + 24) = VT_BYREF + VT_ARRAY + VT_VARIANT
    MemLongLong(e + 32) = e + 48
    For k = 0 To n - 1
        ' (a variable is there as a reference, anything else as itself)
        src = MemLongLong(d + 48) + 24 * k
        If (MemInteger(src) And VT_BYREF) <> 0 Then src = VarView(src, VarPtr(b))
        Outward MemLongLong(sa + 16) + 24 * k, src
    Next
    If Level = 0 Then MemLongLong(e + 72) = sa Else MemLongLong(e + 72) = e + 48
    Exit Sub
Failed:
    ComClear F, I + 1
    RaisePending
End Sub

' What N entries at F hold is let go.
Private Sub ComClear(ByVal F As LongLong, ByVal N As Long)
    Dim k As Long, e As LongLong
    For k = 0 To N - 1
        e = F + 80 * k
        ClearSides e + 24, e + 48, 1
        If MemLongLong(e) = 0 And MemLongLong(e + 16) <> 0 Then MemFree MemLongLong(e + 16): MemLongLong(e + 16) = 0
    Next
End Sub

' After the call, which gave Hr: what the object left in the N entries at F goes back into the variables; its error is raised.
Public Sub ComDone(ByVal F As LongLong, ByVal N As Long, ByVal Hr As Long, ByVal Obj As LongLong, ByVal IidLo As LongLong, ByVal IidHi As LongLong, _
    ByVal Who As LongLong)
    Dim k As Long, e As LongLong
    On Error GoTo Failed
    If Hr >= 0 Then
        For k = 0 To N - 1
            e = F + 80 * k
            ArgBack e, e + 24, e + 48
        Next
    End If
    ComClear F, N
    If Hr < 0 Then ComFail Hr, Obj, IidLo, IidHi, Who
    Exit Sub
Failed:
    ComClear F, N
    RaisePending
End Sub

' The error Hr that a member of the interface Iid of Obj gave, with what the object says about it. Who: the String "member' of object 'interface".
Public Sub ComFail(ByVal Hr As Long, ByVal Obj As LongLong, ByVal IidLo As LongLong, ByVal IidHi As LongLong, ByVal Who As LongLong)
    Dim e As Trouble, n As Long, told As Boolean, p As LongLong, q As LongLong
    If ProjectCarried Then
        p = ComNear(Obj, IidLo, IidHi, VarPtr(q))
        told = OleErrorOf(p, IidLo, IidHi, VarPtr(e))
        If p <> 0 Then ObjRelease p
    Else
        told = OleErrorOf(Obj, IidLo, IidHi, VarPtr(e))
    End If
    If told Then
        MemLong(VarPtr(e) + 56) = Hr
        Fail DISP_E_EXCEPTION, VarPtr(e)
    End If
    n = NumberOf(Hr)
    If n > 0 Then If ErrorText(n) <> ErrorText(1) Then Fail Hr, 0
    ErrClear
    ErrRaise n, "", "Method '" & StrTake(StrCopy(Who)) & "' failed", "", 0, True, False
End Sub

' The Variant at B for an argument of a member that is called by its number: the value at P of the type Vt, or a reference to the variable there.
Public Sub ComBox(ByVal B As LongLong, ByVal Vt As Long, ByVal IsRef As Long, ByVal P As LongLong)
    If IsRef <> 0 Then
        If Vt = VT_VARIANT Then If (MemInteger(P) And VT_BYREF) <> 0 Then MemCopy B, P, 24: Exit Sub
        MemLongLong(B) = VT_BYREF + Vt
        MemLongLong(B + 8) = P
        If Vt = VT_OBJECT Then MemLongLong(B + 16) = ObjectInfo()
        Exit Sub
    End If
    MemLongLong(B) = Vt
    Select Case Vt
    Case VT_VARIANT: MemCopy B, P, 24
    Case VT_DECIMAL
        MemCopy B, P, 16
        MemInteger(B) = VT_DECIMAL
    Case 2, 11: MemInteger(B + 8) = MemInteger(P)
    Case 3, 4: MemLong(B + 8) = MemLong(P)
    Case 17: MemByte(B + 8) = MemByte(P)
    Case Else: MemLongLong(B + 8) = MemLongLong(P)
    End Select
End Sub

Public Sub ComBoxArray(ByVal B As LongLong, ByRef A As Variant)
    MemCopy B, VarPtr(A), 24
End Sub

' Member Id of Obj, an IDispatch: Kind, Args, Count and Out as Invoke's. Rest: the reference to a ParamArray, whose elements come after the
' arguments, or 0.
Public Sub ComById(ByVal Obj As LongLong, ByVal Id As Long, ByVal Kind As Long, ByVal Args As LongLong, ByVal Count As Long, ByVal Rest As LongLong, _
    ByVal Out As LongLong)
    Dim list As LongLong, d As LongLong, n As Long, k As Long
    If Rest <> 0 Then d = ArrayOf(Rest): n = ArrTotal(d)
    If n = 0 Then
        Invoke Obj, Id, Kind, Args, Count, 0, 0, Out
        Exit Sub
    End If
    On Error GoTo Failed
    list = MemAlloc(8 * CLngLng(Count + n + 1))
    For k = 0 To Count - 1
        MemLongLong(list + 8 * k) = MemLongLong(Args + 8 * k)
    Next
    For k = 0 To n - 1
        MemLongLong(list + 8 * (Count + k)) = MemLongLong(d + 48) + 24 * k
    Next
    MemLongLong(list + 8 * (Count + n)) = MemLongLong(Args + 8 * Count)
    Invoke Obj, Id, Kind, list, Count + n, 0, 0, Out
    MemFree list
    Exit Sub
Failed:
    If list <> 0 Then MemFree list
    RaisePending
End Sub

' ---------------------------------------------------------------- what an object is

' The name of the object's class: from the object itself (IProvideClassInfo), or from the description of its members.
Public Function SysComTypeName(ByVal Obj As LongLong) As String
    Dim g As Guid, p As LongLong, info As LongLong, b As LongLong
    If ProjectCarried Then
        p = Near(Obj)
        If p <> 0 Then SysComTypeName = SysComTypeName(p): ObjRelease p: Exit Function
    End If
    g.Lo = &H101ABAB4B196B283^: g.Hi = &H71D3400AA009CB6^
    If ComCall(Obj, 0, VarPtr(g), VarPtr(p)) >= 0 Then
        If ComCall(p, 3, VarPtr(info)) < 0 Then info = 0
        ObjRelease p
    End If
    If info = 0 Then
        ' (a UBE program tells the name of any class of its own)
        g.Lo = IID_UBENAME: g.Hi = IID_UBENAME
        If ComCall(Obj, 0, VarPtr(g), VarPtr(b)) = 0 And b <> 0 Then
            SysComTypeName = StrTake(OwnText(b))
            SysFreeString b
            Exit Function
        End If
        g.Lo = &H13D^: g.Hi = IID_TAIL                    ' IClientSecurity: an object of another process, or apartment
        If ComCall(Obj, 0, VarPtr(g), VarPtr(p)) >= 0 Then
            ObjRelease p
            If AskedName(Obj, SysComTypeName) Then Exit Function
        End If
    End If
    SysComTypeName = "Unknown"
    If info = 0 Then
        g.Lo = IID_DISPATCH: g.Hi = IID_TAIL
        If ComCall(Obj, 0, VarPtr(g), VarPtr(p)) < 0 Then Exit Function
        SysComTypeName = "Object"
        If ComCall(p, 4, 0, SysTextLcid(), VarPtr(info)) < 0 Then info = 0
        ObjRelease p
        If info = 0 Then Exit Function
    End If
    If ComCall(info, 12, -1, VarPtr(b), 0, 0, 0) >= 0 And b <> 0 Then
        SysComTypeName = StrTake(OwnText(b))
        SysFreeString b
        If Left$(SysComTypeName, 1) = "_" Then SysComTypeName = Mid$(SysComTypeName, 2)
    End If
    ObjRelease info
End Function

Private Function AskedName(ByVal Obj As LongLong, ByRef Name As String) As Boolean
    Dim g As Guid, none As Guid, p As LongLong, c As Call1, r As Box, hr As Long
    g.Lo = IID_DISPATCH: g.Hi = IID_TAIL
    If ComCall(Obj, 0, VarPtr(g), VarPtr(p)) < 0 Then Exit Function
    hr = ComCall(p, 6, ID_NAME, VarPtr(none), 0, 1, VarPtr(c), VarPtr(r), 0, 0)
    ObjRelease p
    If hr >= 0 And (MemInteger(VarPtr(r)) And &HFFFF&) = VT_STRING Then Name = StrTake(OwnText(MemLongLong(VarPtr(r) + 8))): AskedName = True
    Clear VarPtr(r), 1
End Function

' A and B (not 0, at least one of another program) are the same object: COM tells by their IUnknown.
Public Function SysComSame(ByVal A As LongLong, ByVal B As LongLong) As Boolean
    Dim g As Guid, p As LongLong, q As LongLong
    If ProjectCarried Then
        p = Near(A): q = Near(B)
        If p <> 0 Or q <> 0 Then
            SysComSame = SysComSame(IIf(p <> 0, p, A), IIf(q <> 0, q, B))
            If p <> 0 Then ObjRelease p
            If q <> 0 Then ObjRelease q
            Exit Function
        End If
    End If
    g.Hi = IID_TAIL
    If ComCall(A, 0, VarPtr(g), VarPtr(p)) < 0 Then Exit Function
    If ComCall(B, 0, VarPtr(g), VarPtr(q)) >= 0 Then ObjRelease q Else q = 0
    ObjRelease p
    SysComSame = (p = q)
End Function

' ---------------------------------------------------------------- For Each

' The enumerator of the object Obj (IEnumVARIANT), counted.
Public Function SysComEach(ByVal Obj As LongLong) As LongLong
    Dim disp As LongLong, v As Box
    disp = DispatchOf(Obj)
    On Error GoTo Failed
    Invoke disp, -4, LK_READ, 0, 0, 0, 0, VarPtr(v)
    ObjRelease disp
    disp = 0
    If (MemInteger(VarPtr(v)) And &H7FFF&) <> VT_OBJECT Or v.Value = 0 Then RaiseNumber 451
    SysComEach = SysComEnum(v.Value)
    VarFree VarPtr(v)
    Exit Function
Failed:
    If disp <> 0 Then ObjRelease disp
    VarFree VarPtr(v)
    RaisePending
End Function

' The object Obj as an enumerator, counted: error 451 when it is none.
Public Function SysComEnum(ByVal Obj As LongLong) As LongLong
    Dim g As Guid
    g.Lo = IID_ENUMVARIANT: g.Hi = IID_TAIL
    If ComCall(Obj, 0, VarPtr(g), VarPtr(SysComEnum)) < 0 Then RaiseNumber 451
End Function

' The next item of the enumerator E, into Out (which holds nothing): False when there is none.
Public Function SysComNext(ByVal E As LongLong, ByVal Out As LongLong) As Boolean
    Dim v As Box, got As LongLong, hr As Long
    hr = ComCall(E, 3, 1, VarPtr(v), VarPtr(got))
    If hr < 0 Then Fail hr, 0
    If hr <> 0 Then Exit Function
    On Error GoTo Failed
    Homeward Out, VarPtr(v)
    Clear VarPtr(v), 1
    SysComNext = True
    Exit Function
Failed:
    Clear VarPtr(v), 1
    RaisePending
End Function

' ---------------------------------------------------------------- CreateObject, GetObject

' CreateObject(Class, Server): the new object, counted. (The program's own classes are tried before: Interaction.CreateObject.)
Public Function SysComCreate(ByVal Class As String, ByVal Server As String) As LongLong
    Dim id As Guid, hr As Long, p As LongLong
    If Class = "" Then RaiseNumber 429
    OleStart
    Do While Left$(Server, 1) = "\": Server = Mid$(Server, 2): Loop
    If ServeOwn <> 0 And Server = "" Then
        hr = ComCall(ServeOwn, -1, MemLongLong(VarPtr(Class)), VarPtr(p))
        If hr < 0 Then Fail hr, 0
        If hr = 0 Then SysComCreate = Best(p): Exit Function
    End If
    If Server <> "" Then
        If StrComp(Server, OleComputer(), 1) <> 0 Then
            hr = OleCreateThere(Class, Server, p)
            If hr < 0 Then Fail hr, 0
            MakeReady p
            SysComCreate = Best(p)
            Exit Function
        End If
    End If
    If InStr(Class, ".") > 1 Then
        hr = Beside(Left$(Class, InStr(Class, ".") - 1) & ".dll", Class, 0, p, True)
        If hr = &H80040154 Then hr = Beside(Left$(Class, InStr(Class, ".") - 1) & ".exe", Class, 0, p, True)
        If hr <> &H80040154 Then
            If hr < 0 Then Fail hr, 0
            MakeReady p
            SysComCreate = Best(p)
            Exit Function
        End If
    End If
    hr = OleClassId(Class, VarPtr(id))
    If hr < 0 Then
        ' no class of that name: the name of an object
        hr = OleBind(Class, p)
        If hr < 0 Or p = 0 Then RaiseNumber 429
        SysComCreate = Best(p)
        Exit Function
    End If
    hr = OleCreate(VarPtr(id), VarPtr(p))
    If hr < 0 Then Fail hr, 0
    MakeReady p
    SysComCreate = Best(p)
End Function

' A new object that keeps its state in a stream or property bag is told to start afresh.
Private Sub MakeReady(ByVal Obj As LongLong)
    Dim g As Guid, p As LongLong, hr As Long
    g.Lo = &H101B4E077FD52380^: g.Hi = &H13C72E2B00082DAE^          ' IPersistStreamInit
    If ComCall(Obj, 0, VarPtr(g), VarPtr(p)) >= 0 Then
        hr = ComCall(p, 8)
    Else
        g.Lo = &H11CE42CB37D84F60^: g.Hi = &H51B84B00AA003581^      ' IPersistPropertyBag
        If ComCall(Obj, 0, VarPtr(g), VarPtr(p)) < 0 Then Exit Sub
        hr = ComCall(p, 4)
    End If
    ObjRelease p
    If hr < 0 And hr <> E_NOTIMPL Then
        ObjRelease Obj
        Fail hr, 0
    End If
End Sub

' The object P as its IDispatch when it has one.
Private Function Best(ByVal P As LongLong) As LongLong
    Dim g As Guid, q As LongLong
    Best = P
    g.Lo = IID_DISPATCH: g.Hi = IID_TAIL
    If ComCall(P, 0, VarPtr(g), VarPtr(q)) < 0 Then Exit Function
    ObjRelease P
    Best = q
End Function

' GetObject(Path, Class); what is not given is False beside it.
Public Function SysComGet(ByVal Path As String, ByVal HasPath As Boolean, ByVal Class As String, ByVal HasClass As Boolean) As LongLong
    Dim id As Guid, g As Guid, hr As Long, p As LongLong, f As LongLong
    OleStart
    If Not HasClass Then
        hr = OleBind(Path, p)
        If hr < 0 Then Fail hr, 0
        If p = 0 Then RaiseNumber 429
        SysComGet = Best(p)
        Exit Function
    End If
    ' ("" as the path asks for a new object)
    If HasPath And Path = "" Then SysComGet = SysComCreate(Class, ""): Exit Function
    hr = OleClassId(Class, VarPtr(id))
    If hr < 0 Then Fail hr, 0
    If Not HasPath Then
        hr = OleActive(VarPtr(id), VarPtr(p))
        If hr < 0 Then Fail hr, 0
        SysComGet = Best(p)
        Exit Function
    End If
    hr = OleCreate(VarPtr(id), VarPtr(p))
    If hr < 0 Then Fail hr, 0
    g.Lo = IID_PERSISTFILE: g.Hi = IID_TAIL
    If ComCall(p, 0, VarPtr(g), VarPtr(f)) < 0 Then ObjRelease p: RaiseNumber 432
    hr = ComCall(f, 5, StrPtr(Path), 0)
    ObjRelease f
    If hr <> 0 Then ObjRelease p
    If hr > 0 Then RaiseNumber 429
    If hr < 0 Then Fail hr, 0
    SysComGet = Best(p)
End Function

' ---------------------------------------------------------------- the program's objects as COM sees them
' These are the first seven slots of every vtable (CodeGen.ComSymbol). COM calls them on any thread.

' Never called: it is here for the AddressOf, which makes the functions that the vtables have.
Public Sub ComFaces(ByRef A() As LongLong)
    A(0) = AddressOf ComQuery: A(1) = AddressOf ComAddRef: A(2) = AddressOf ComRelease: A(3) = AddressOf ComInfoCount
    A(4) = AddressOf ComInfo: A(5) = AddressOf ComIds: A(6) = AddressOf ComInvoke
End Sub

Public Function ComQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim lo As LongLong, at As LongLong, ci As LongLong, k As LongLong, p As LongLong
    MemLongLong(Out) = 0
    lo = MemLongLong(Iid)
    ComQuery = E_NOINTERFACE
    ' an interface of a type library that its class implements
    at = StartOf(This)
    ci = MemLongLong(MemLongLong(at) - 16)
    For k = 0 To MemLongLong(ci + 32) - 1
        p = MemLongLong(ci + 64 + 16 * k)
        If MemLongLong(p + 8) = -3 Then
            If MemLongLong(p + 64) = lo And MemLongLong(p + 72) = MemLongLong(Iid + 8) Then
                MemLongLong(Out) = FaceNew(at + MemLongLong(ci + 72 + 16 * k), p, MemLongLong(p + 80))
                ComQuery = 0
                Exit Function
            End If
        End If
    Next
    If lo = &H101B548FDF0B3D60^ And MemLongLong(Iid + 8) = &H19D12B2B0008658E^ Then
        ' ISupportErrorInfo
        ErrorTable(0) = AddressOf FaceQuery: ErrorTable(1) = AddressOf FaceAddRef: ErrorTable(2) = AddressOf FaceRelease: ErrorTable(3) = AddressOf FaceTells
        MemLongLong(Out) = FaceNew(at, 0, VarPtr(ErrorTable(0)))
        ComQuery = 0
        Exit Function
    End If
    If ServeAsk <> 0 Then
        p = SeenAs(at)
        If p <> 0 Then
            If lo = IID_DISPATCH And MemLongLong(Iid + 8) = IID_TAIL Then MemLongLong(Out) = HandOut(at): ComQuery = 0: Exit Function
            ComQuery = ComCall(ServeAsk, -1, at, p, Iid, Out)
            If ComQuery = 0 Then Exit Function
        ElseIf lo = 25 And ServeLoop <> 0 Then
            ' (IExternalConnection: an ActiveX EXE lives as long as others hold any object of it)
            ComQuery = ComCall(ServeAsk, -1, at, 0, Iid, Out): Exit Function
        End If
    End If
    If lo = MemLongLong(Iid + 8) Then
        ' questions of UBE's own
        If lo = IID_UBENAME Then MemLongLong(Out) = NewText(MemLongLong(ci)): ComQuery = 0 Else If OleAnswer(lo, Out) Then ComQuery = 0
        Exit Function
    End If
    If DataFace <> 0 And MemLongLong(Iid + 8) <> IID_TAIL Then
        ComQuery = ComCall(DataFace, -1, at, SeenAs(at), Iid, Out)
        If ComQuery = 0 Then Exit Function
    End If
    If HostFace <> 0 And Not (MemLongLong(Iid + 8) = IID_TAIL And (lo = 0 Or lo = IID_DISPATCH)) Then
        ComQuery = ComCall(HostFace, -1, at, Iid, Out)
        If ComQuery = 0 Then Exit Function
    End If
    If MemLongLong(Iid + 8) <> IID_TAIL Then Exit Function
    If lo = 0 Or lo = IID_DISPATCH Then
        This = StartOf(This)
        ObjAddRef This
        MemLongLong(Out) = This
        ComQuery = 0
    ElseIf lo = IID_ENUMVARIANT Then
        If LateIsEnum(This) Then MemLongLong(Out) = NewEnum(This): ComQuery = 0
    End If
End Function

Public Function ComAddRef(ByVal This As LongLong) As Long
    ObjAddRef This
    ComAddRef = MemLongLong(StartOf(This) + 8) And &H7FFFFFFF
End Function

Public Function ComRelease(ByVal This As LongLong) As Long
    ComRelease = (MemLongLong(StartOf(This) + 8) - 1) And &H7FFFFFFF
    ObjRelease This
End Function

' No description of the members: a component gives the ones of its classes with FaceNew's objects.
Public Function ComInfoCount(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLong(Out) = 0
End Function

Public Function ComInfo(ByVal This As LongLong, ByVal Index As Long, ByVal Lcid As Long, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    ComInfo = E_NOTIMPL
End Function

' The String of the text at P, which ends in 0.
Private Function TextAt(ByVal P As LongLong) As String
    Dim n As LongLong, s As LongLong
    Do While MemInteger(P + n) <> 0: n = n + 2: Loop
    s = StrAlloc(n)
    MemCopy s, P, n
    TextAt = StrTake(s)
End Function

Public Function ComIds(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Names As LongLong, ByVal Count As Long, ByVal Lcid As Long, _
    ByVal Ids As LongLong) As Long
    Dim k As Long, id As Long
    On Error GoTo Failed
    For k = 0 To Count - 1
        If k = 0 Then
            id = LateId(This, LCase$(TextAt(MemLongLong(Names))))
            MemLong(Ids) = id
        ElseIf id >= 0 Then
            MemLong(Ids + 4 * k) = LateParamId(This, id, LCase$(TextAt(MemLongLong(Names + 8 * k))))
        Else
            MemLong(Ids + 4 * k) = -1
        End If
        If MemLong(Ids + 4 * k) = -1 Then ComIds = DISP_E_UNKNOWNNAME
    Next
    Exit Function
Failed:
    ComIds = &H8007000E
    ErrClear
End Function

' An argument that comes in: the VARIANT V as the argument A (a Variant, or a reference to a variable of the caller). Side is a place beside it.
Private Sub ArgIn(ByVal V As LongLong, ByVal A As LongLong, ByVal Side As LongLong)
    Dim t As Long, at As LongLong
    t = MemInteger(V) And &HFFFF&
    If (t And VT_BYREF) = 0 Then
        Homeward A, V
        If t = VT_ARRAY + VT_OBJECT Or t = VT_ARRAY + VT_UNKNOWN Then MemLong(A + 4) = LOOSE_ARRAY
        Exit Sub
    End If
    t = t - VT_BYREF
    at = MemLongLong(V + 8)
    Select Case t
    Case 2 To 7, 11, VT_DECIMAL, 17, VT_LONGLONG
        MemLongLong(A + 8) = at
    Case VT_OBJECT, VT_UNKNOWN
        MemLongLong(A + 8) = at
        MemLongLong(A + 16) = ObjectInfo()
        t = VT_OBJECT
    Case VT_VARIANT
        Homeward Side, at
        MemLongLong(A + 8) = Side
        MemLongLong(A + 16) = MemLongLong(Side + 8)     ' to see whether it was changed
    Case VT_STRING
        If MemLongLong(at) <> 0 Then MemLongLong(Side) = OwnText(MemLongLong(at))
        MemLongLong(A + 8) = Side
    Case Is >= VT_ARRAY
        t = t - VT_ARRAY
        MemLongLong(Side) = OwnArray(MemLongLong(at), t)
        t = t + VT_ARRAY
        MemLongLong(A + 8) = Side
        If MemLongLong(Side) <> 0 Then MemLongLong(A + 16) = MemLongLong(MemLongLong(Side) + 40)
    Case Else
        Homeward A, V
        Exit Sub
    End Select
    MemLongLong(A) = VT_BYREF + t
    If t = VT_ARRAY + VT_OBJECT Then MemLong(A + 4) = LOOSE_ARRAY
End Sub

' After the call: what the method left beside the argument goes back to the caller.
Private Sub ArgHome(ByVal V As LongLong, ByVal A As LongLong, ByVal Side As LongLong)
    Dim t As Long, at As LongLong, b As Box, s As LongLong, w As Long, hr As Long
    If MemLongLong(A + 8) <> Side Or (MemInteger(A) And VT_BYREF) = 0 Then Exit Sub
    t = (MemInteger(V) And &HFFFF&) - VT_BYREF
    at = MemLongLong(V + 8)
    Select Case t
    Case VT_VARIANT
        w = MemInteger(Side) And &H7FFF&
        If w < VT_VARIANT And w <> VT_STRING And w = MemInteger(at) And MemLongLong(Side + 8) = MemLongLong(A + 16) Then Exit Sub
        If w = VT_STRING And w = MemInteger(at) Then If SameText(MemLongLong(Side + 8), MemLongLong(at + 8)) Then Exit Sub
        Outward VarPtr(b), Side
        hr = VariantClear(at)
        MemCopy at, VarPtr(b), 24
    Case VT_STRING
        If SameText(MemLongLong(Side), MemLongLong(at)) Then Exit Sub
        s = NewText(MemLongLong(Side))
        SysFreeString MemLongLong(at)
        MemLongLong(at) = s
    Case Is >= VT_ARRAY
        s = NewArray(MemLongLong(Side), t - VT_ARRAY)
        If MemLongLong(at) <> 0 Then hr = SafeArrayDestroy(MemLongLong(at))
        MemLongLong(at) = s
    End Select
End Sub

' The N arguments at Args, and what is beside them, are let go.
Private Sub ClearIn(ByVal Args As LongLong, ByVal Sides As LongLong, ByVal N As Long)
    Dim k As Long, a As LongLong, t As Long
    For k = 0 To N - 1
        a = Args + 24 * k
        t = MemInteger(a) And &H7FFF&
        If (t And VT_BYREF) = 0 Then
            VarFree a
        ElseIf MemLongLong(a + 8) = Sides + 24 * k Then
            t = t - VT_BYREF
            If t = VT_VARIANT Then
                VarFree Sides + 24 * k
            ElseIf t = VT_STRING Then
                StrFree MemLongLong(Sides + 24 * k)
            Else
                ArrFree MemLongLong(Sides + 24 * k)
            End If
        End If
    Next
End Sub

Public Function ComInvoke(ByVal This As LongLong, ByVal Id As Long, ByVal Iid As LongLong, ByVal Lcid As Long, ByVal Flags As Long, _
    ByVal Params As LongLong, ByVal Result As LongLong, ByVal Trouble1 As LongLong, ByVal WrongAt As LongLong) As Long
    If Id = ID_NAME And Result <> 0 Then
        MemLongLong(Result) = VT_STRING
        MemLongLong(Result + 8) = NewText(MemLongLong(MemLongLong(MemLongLong(StartOf(This)) - 16)))
        Exit Function
    End If
    If ProjectCarried Then ComInvoke = ServeCarried(This, 0, Id, Flags, Params, Result, Trouble1) Else ComInvoke = Serve(This, 0, Id, Flags, Params, Result, Trouble1)
End Function

' The event Id, for the one at This (Hosts.TeTell).
Public Function ComEvent(ByVal This As LongLong, ByVal Id As Long, ByVal Params As LongLong) As Long
    ComEvent = Serve(This, -1, Id, LK_METHOD, Params, 0, 0)
End Function

' The same in a program with threads: an event, or the work of another program, comes in by Carry.EventComes as all others do.
Private Function ServeCarried(ByVal This As LongLong, ByVal Handler As LongLong, ByVal Id As Long, ByVal Flags As Long, ByVal Params As LongLong, _
    ByVal Result As LongLong, ByVal Trouble1 As LongLong) As Long
    Dim used(0 To EVENT_TOP) As LongLong
    EventComes VarPtr(used(0)), IIf(Handler > 0, This, 0)
    ServeCarried = Serve(This, Handler, Id, Flags, Params, Result, Trouble1)
    EventGone VarPtr(used(0))
End Function

' Handler (0: none): the record of the handler that is called instead of member Id (-1: HostTells). An error in it ends the program.
Private Function Serve(ByVal This As LongLong, ByVal Handler As LongLong, ByVal Id As Long, ByVal Flags As Long, ByVal Params As LongLong, _
    ByVal Result As LongLong, ByVal Trouble1 As LongLong) As Long
    Dim n As Long, named As Long, vars As LongLong, ids As LongLong, room As LongLong, sides As LongLong, places As LongLong
    Dim big As LongLong, k As Long, at As Long, count As Long, value As LongLong, kind As Long, out As Box, back As Box, highest As Long
    vars = MemLongLong(Params)
    ids = MemLongLong(Params + 8)
    n = MemLong(Params + 16)
    named = MemLong(Params + 20)
    kind = Flags And 15
    If (kind And LK_READ) <> 0 Then kind = LK_READ
    If (kind And LK_LET) <> 0 Then kind = LK_LET
    If (kind And LK_SET) <> 0 And kind <> LK_LET Then kind = LK_SET
    If kind = LK_READ Then value = -1
    On Error GoTo Failed
    ' the numbers of named arguments are their places
    highest = n
    For k = 0 To named - 1
        at = MemLong(ids + 4 * k)
        If at > 1000 Then RaiseNumber 448
        If at >= highest Then highest = at + 1
    Next
    big = MemAlloc(48 * CLngLng(n + 1) + 8 * CLngLng(highest + 2))
    room = big
    sides = room + 24 * CLngLng(n + 1)
    places = sides + 24 * CLngLng(n + 1)
    For k = 0 To n - 1
        ArgIn vars + 24 * k, room + 24 * k, sides + 24 * k
    Next
    count = n - named
    For k = 0 To named - 1
        at = MemLong(ids + 4 * k)
        If at = DISPID_PROPERTYPUT Then
            value = room + 24 * k
        Else
            If at < 0 Then RaiseNumber 448
            MemLongLong(places + 8 * at) = room + 24 * k
            If at >= count Then count = at + 1
        End If
    Next
    For k = 0 To n - named - 1
        If MemLongLong(places + 8 * k) <> 0 Then RaiseNumber 448
        MemLongLong(places + 8 * k) = room + 24 * (n - 1 - k)
    Next
    If value = 0 Then
        ' (a caller that does not name the value: it comes last)
        If count = 0 Then RaiseNumber 449
        count = count - 1
        value = MemLongLong(places + 8 * count)
    End If
    If value <> -1 Then
        If kind = LK_LET And Handler <> 0 Then
            LateReadValue VarPtr(back), value
            value = VarPtr(back)
        End If
        MemLongLong(places + 8 * count) = value
    End If
    If Handler = -1 Then
        k = ComCall(HostTells, -1, This, Id, places, count)
    ElseIf Handler <> 0 Then
        LateHandle This, Handler, places, count
    ElseIf Not LateServe(This, Id, kind, places, count, VarPtr(out)) Then
        Serve = DISP_E_MEMBERNOTFOUND
    End If
    If Serve = 0 Then
        For k = 0 To n - 1
            ArgHome vars + 24 * k, room + 24 * k, sides + 24 * k
        Next
        If Result <> 0 Then
            MemZero Result, 24
            Outward Result, VarPtr(out)
        End If
    End If
    VarFree VarPtr(out)
    VarFree VarPtr(back)
    ClearIn room, sides, n
    MemFree big
    Exit Function
Failed:
    If Handler <> 0 Then EventEnd 1
    Serve = DISP_E_EXCEPTION
    Tell Trouble1
    VarFree VarPtr(out)
    VarFree VarPtr(back)
    If big <> 0 Then
        ClearIn room, sides, n
        MemFree big
    End If
    ErrClear
End Function

' ---------------------------------------------------------------- interfaces of type libraries that the program implements
' What COM gets for such an interface is a small object. +0 the table of its members (ClassGen.WriteFace; the functions are those of
' ComTypes.WriteThunk), +8 its count, +16 the object's own pointer for the interface, which it holds, +24 the class info (0: of ISupportErrorInfo).

Private ErrorTable(0 To 3) As LongLong
Public LooksOut As LongLong                ' FarLooks.LookOut, LookCast (for Runtime.ObjCast) and LookFollow (for StdFont), from LooksReady on
Public LooksCast As LongLong
Public FontFollows As LongLong
Public FontGivesBack As LongLong              ' FontHolds.HeldBack, once a font has kept a handle
Public DataFace As LongLong               ' Givers.GiverAsk, from the first data source or data consumer on
Public HostInside As LongLong              ' Hosts.InsideOfHost, FaceOfHost and TeTell, from the first ActiveX control on a form on
Public HostFace As LongLong
Public HostTells As LongLong

Public Function FaceNew(ByVal P As LongLong, ByVal Info As LongLong, ByVal Table As LongLong) As LongLong
    FaceNew = MemAlloc(32)
    MemLongLong(FaceNew) = Table
    MemLongLong(FaceNew + 8) = 1
    MemLongLong(FaceNew + 16) = P
    MemLongLong(FaceNew + 24) = Info
    ObjAddRef P
End Function

' The object of this program behind P, or 0 when P is another program's.
Public Function SysComInner(ByVal P As LongLong) As LongLong
    Dim f As LongLong
    f = AddressOf FaceRelease
    If MemLongLong(MemLongLong(P) + 16) = f Then SysComInner = StartOf(MemLongLong(P + 16))
End Function

Public Function FaceQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim p As LongLong
    p = MemLongLong(This + 24)
    If p <> 0 Then
        If MemLongLong(p + 64) = MemLongLong(Iid) And MemLongLong(p + 72) = MemLongLong(Iid + 8) Then
            MemLongLong(Out) = This
            FaceQuery = EnumAddRef(This) And 0
            Exit Function
        End If
    End If
    FaceQuery = ComQuery(MemLongLong(This + 16), Iid, Out)
End Function

Public Function FaceAddRef(ByVal This As LongLong) As Long
    FaceAddRef = AtomicAdd(MemLongLong(This + 8), 1)
End Function

Public Function FaceRelease(ByVal This As LongLong) As Long
    FaceRelease = AtomicAdd(MemLongLong(This + 8), -1)
    If FaceRelease > 0 Then Exit Function
    ObjRelease MemLongLong(This + 16)
    MemFree This
End Function

' ISupportErrorInfo: every member tells what went wrong.
Public Function FaceTells(ByVal This As LongLong, ByVal Iid As LongLong) As Long
End Function

' A member that VB has no form for.
Public Function FaceNone(ByVal This As LongLong) As Long
    FaceNone = E_NOTIMPL
End Function

' The description of the interface, counted, 0: this system has none. The object itself answers for its members then.
Private Function FaceInfo(ByVal This As LongLong) As LongLong
    FaceInfo = OleFaceInfo(MemLongLong(This + 24))
End Function

Public Function FaceInfoCount(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLong(Out) = 1
End Function

Public Function FaceDescribe(ByVal This As LongLong, ByVal Index As Long, ByVal Lcid As Long, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    If Index <> 0 Then FaceDescribe = &H8002000B: Exit Function          ' DISP_E_BADINDEX
    MemLongLong(Out) = FaceInfo(This)
    If MemLongLong(Out) = 0 Then FaceDescribe = E_NOTIMPL
End Function

Public Function FaceIds(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Names As LongLong, ByVal Count As Long, ByVal Lcid As Long, _
    ByVal Ids As LongLong) As Long
    Dim info As LongLong
    info = FaceInfo(This)
    If info = 0 Then FaceIds = ComIds(MemLongLong(This + 16), Iid, Names, Count, Lcid, Ids): Exit Function
    FaceIds = OleIds(info, Names, Count, Ids)
    ObjRelease info
End Function

Public Function FaceInvoke(ByVal This As LongLong, ByVal Id As Long, ByVal Iid As LongLong, ByVal Lcid As Long, ByVal Flags As Long, _
    ByVal Params As LongLong, ByVal Result As LongLong, ByVal Trouble1 As LongLong, ByVal WrongAt As LongLong) As Long
    Dim info As LongLong
    If Id <> ID_NAME Then info = FaceInfo(This)
    If info = 0 Then FaceInvoke = ComInvoke(MemLongLong(This + 16), Id, Iid, Lcid, Flags, Params, Result, Trouble1, WrongAt): Exit Function
    FaceInvoke = OleInvoke(This, info, Id, Flags, Params, Result, Trouble1, WrongAt)
    ObjRelease info
End Function

' What the functions of ComTypes.WriteThunk use. ...Back: a value goes to the caller's place P, which gets rid of what it had unless Fresh is 1.
' When Fresh is 2, P only gets rid of it.

Public Function ComText(ByVal B As LongLong) As String
    MemLongLong(VarPtr(ComText)) = OwnText(B)
End Function

Public Sub ComTextBack(ByVal P As LongLong, ByVal S As LongLong, ByVal Fresh As Long)
    Dim n As LongLong
    If Fresh = 2 Then SysFreeString MemLongLong(P): MemLongLong(P) = 0: Exit Sub
    If Fresh = 0 Then If SameText(S, MemLongLong(P)) Then Exit Sub
    n = NewText(S)
    If Fresh = 0 Then SysFreeString MemLongLong(P)
    MemLongLong(P) = n
End Sub

Public Function ComWide(ByVal P As LongLong) As String
    If P <> 0 Then ComWide = TextAt(P)
End Function

Public Function ComNarrow(ByVal P As LongLong) As String
    Dim n As LongLong, c As Long, b() As Byte
    If P = 0 Then Exit Function
    Do While MemByte(P + n) <> 0: n = n + 1: Loop
    If n = 0 Then Exit Function
    ReDim b(0 To n - 1)
    MemCopy VarPtr(b(0)), P, n
    ComNarrow = StrConv(b, vbUnicode)
End Function

' V (which holds nothing) gets the VARIANT at P.
Public Sub ComVariant(ByVal V As LongLong, ByVal P As LongLong)
    Homeward V, P
End Sub

Public Sub ComVariantBack(ByVal P As LongLong, ByVal V As LongLong, ByVal Fresh As Long)
    Dim b As Box, hr As Long
    If Fresh = 2 Then hr = VariantClear(P): Exit Sub
    Outward VarPtr(b), V
    If Fresh = 0 Then hr = VariantClear(P)
    MemCopy P, VarPtr(b), 24
End Sub

Public Sub ComGive(ByVal P As LongLong, ByVal V As Variant)
    ComVariantBack P, VarPtr(V), 1
End Sub

' The object variable at V (which holds nothing) gets the object P.
Public Sub ComObject(ByVal V As LongLong, ByVal P As LongLong)
    MemLongLong(V) = TakeIn(P)
End Sub

' The same for a variable of a class of a type library: P is the interface that it needs, also when the object is one of this program.
Public Sub ComKeep(ByVal V As LongLong, ByVal P As LongLong)
    ObjAddRef P
    MemLongLong(V) = P
End Sub

' P is an object of this program, which the variable at V (which holds nothing) gets.
Public Function ComInside(ByVal P As LongLong, ByVal V As LongLong) As Boolean
    Dim o As LongLong
    If ObjForeign(P) Then o = SysComInner(P) Else o = StartOf(P)
    If o = 0 Then Exit Function
    ObjAddRef o
    MemLongLong(V) = o
    ComInside = True
End Function

' The object at P as the interface that other programs know, counted.
Public Function ComOutside(ByVal P As LongLong, ByVal IidLo As LongLong, ByVal IidHi As LongLong) As LongLong
    Dim g As Guid
    g.Lo = IidLo: g.Hi = IidHi
    If ComQuery(StartOf(P), VarPtr(g), VarPtr(ComOutside)) < 0 Then RaiseNumber 13
End Function

' The Variant D gets the value V, whether it is an object or not.
Public Sub ComPut(ByRef D As Variant, ByVal V As Variant)
    If IsObject(V) Then Set D = V Else D = V
End Sub

Public Sub ComObjectBack(ByVal P As LongLong, ByVal V As LongLong, ByVal Fresh As Long)
    Dim o As LongLong
    If Fresh <> 2 Then o = HandOut(MemLongLong(V))
    If Fresh <> 1 Then If MemLongLong(P) <> 0 Then ObjRelease MemLongLong(P)
    MemLongLong(P) = o
End Sub

' Where the array variable A is.
Public Function ComPlace(ByRef A As Variant) As LongLong
    ComPlace = MemLongLong(VarPtr(A) + 8)
End Function

' The array variable A (without elements) gets those of the SAFEARRAY Sa, of the type T.
Public Sub ComArrayIn(ByRef A As Variant, ByVal Sa As LongLong, ByVal T As Long)
    Dim d As LongLong
    d = OwnArray(Sa, T)
    If T = VT_OBJECT Then d = OfClass(d, MemLongLong(VarPtr(A) + 16))
    MemLongLong(MemLongLong(VarPtr(A) + 8)) = d
End Sub

Public Sub ComArrayBack(ByVal P As LongLong, ByRef A As Variant, ByVal T As Long, ByVal Fresh As Long)
    Dim sa As LongLong, hr As Long
    If Fresh <> 2 Then sa = NewArray(MemLongLong(MemLongLong(VarPtr(A) + 8)), T)
    If Fresh <> 1 Then If MemLongLong(P) <> 0 Then hr = SafeArrayDestroy(MemLongLong(P))
    MemLongLong(P) = sa
End Sub

' Arrays of a component's own classes, element by element (ComServer.ArrayTurners). S is a SAFEARRAY, D a descriptor.

' A new array with the bounds of S, for the array variable A; its elements are Nothing.
Public Function ComListNew(ByRef A As Variant, ByVal S As LongLong) As LongLong
    Dim b As LongLong, k As Long, dims As Long, p As LongLong
    If S = 0 Then Exit Function
    dims = MemInteger(S)
    b = MemAlloc(16 * dims)
    For k = 0 To dims - 1
        p = S + 24 + 8 * (dims - 1 - k)
        MemLongLong(b + 16 * k) = MemLong(p + 4)
        MemLongLong(b + 16 * k + 8) = MemLong(p + 4) + (MemLong(p) And &HFFFFFFFF^) - 1
    Next
    On Error GoTo Failed
    ComListNew = ArrNew(dims, 8, 2, MemLongLong(VarPtr(A) + 16), 0, b)
    MemFree b
    Exit Function
Failed:
    MemFree b
    RaisePending
End Function

' A new SAFEARRAY with the bounds of the array variable A, for interfaces with this IID; 0 for none.
Public Function ComListOut(ByRef A As Variant, ByVal IidLo As LongLong, ByVal IidHi As LongLong) As LongLong
    Dim d As LongLong, b As LongLong, k As Long, g As Guid
    d = ArrayOf(VarPtr(A))
    If d = 0 Then Exit Function
    g.Lo = IidLo: g.Hi = IidHi
    b = MemAlloc(8 * MemLongLong(d))
    For k = 0 To MemLongLong(d) - 1
        If MemLongLong(d + 56 + 16 * k) > 2147483647 Or MemLongLong(d + 64 + 16 * k) < -2147483648^ Or MemLongLong(d + 64 + 16 * k) > 2147483647 Then MemFree b: RaiseNumber 6
        MemLong(b + 8 * k) = MemLongLong(d + 56 + 16 * k)
        MemLong(b + 8 * k + 4) = MemLongLong(d + 64 + 16 * k)
    Next
    ComListOut = SafeArrayCreateEx(VT_OBJECT, MemLongLong(d), b, VarPtr(g))
    MemFree b
    If ComListOut = 0 Then RaiseNumber 7
End Function

Public Function ComListCount(ByVal S As LongLong) As LongLong
    Dim k As Long
    If S = 0 Then Exit Function
    ComListCount = 1
    For k = 0 To MemInteger(S) - 1
        ComListCount = ComListCount * (MemLong(S + 24 + 8 * k) And &HFFFFFFFF^)
    Next
End Function

Public Function ComListItem(ByVal S As LongLong, ByVal K As LongLong) As LongLong
    ComListItem = MemLongLong(MemLongLong(S + 16) + 8 * K)
End Function

' Element K gets the object of the variable at V, which has none then.
Public Sub ComListPut(ByVal D As LongLong, ByVal K As LongLong, ByVal V As LongLong)
    MemLongLong(MemLongLong(D + 48) + 8 * K) = MemLongLong(V)
    MemLongLong(V) = 0
End Sub

Public Sub ComListSet(ByVal S As LongLong, ByVal K As LongLong, ByVal V As LongLong)
    MemLongLong(MemLongLong(S + 16) + 8 * K) = MemLongLong(V)
    MemLongLong(V) = 0
End Sub

' The variable at V, which is Nothing, gets element K of the array variable A.
Public Sub ComListGet(ByRef A As Variant, ByVal K As LongLong, ByVal V As LongLong)
    Dim p As LongLong
    p = MemLongLong(MemLongLong(ArrayOf(VarPtr(A)) + 48) + 8 * K)
    If p <> 0 Then ObjAddRef p
    MemLongLong(V) = p
End Sub

Public Sub ComListInto(ByRef A As Variant, ByVal D As LongLong)
    ArrayInto MemLongLong(VarPtr(A) + 8), D
End Sub

' After an error: D goes, the error stays.
Public Sub ComListDrop(ByVal D As LongLong)
    If D <> 0 Then ArrFree D
    RaisePending
End Sub

Public Sub ComListBack(ByVal P As LongLong, ByVal S As LongLong, ByVal Fresh As Long)
    Dim hr As Long
    If Fresh <> 1 Then If MemLongLong(P) <> 0 Then hr = SafeArrayDestroy(MemLongLong(P))
    MemLongLong(P) = S
End Sub

' The thread's error becomes what a caller finds out with OleErrorOf; gives the HRESULT.
Public Function ComTell(ByVal IidLo As LongLong, ByVal IidHi As LongLong) As Long
    ComTell = ErrNumber()
    If ComTell >= 0 And ComTell <= 65535 Then ComTell = &H800A0000 Or ComTell
    If ComTell > 0 Then ComTell = &H80004005
    OleTellError IidLo, IidHi
    ErrClear
End Function

' ---------------------------------------------------------------- events of other programs' objects
' A WithEvents variable of a class of a type library has a small object that the source calls. +0 its vtable, +8 its count, +16 the
' object with the handlers (0 once disconnected; not counted: the source does not keep it alive), +24 the table of the handlers
' (ClassGen.WriteComTable), +32 the connection point, +40 its cookie, +48 the next one in the list, +56 its lock.

Private SinkTable(0 To 6) As LongLong
Private SinkLists(0 To 255) As LongLong         ' all connected ones, by the address of the object with the handlers
Private SinkLock As LongLong

' Connects the handlers in Table of object Owner to the events of Source (0: to none) and disconnects them from what they were connected
' to. Error 459 when Source does not have the events: the old connection stays.
Public Sub ComSinkSet(ByVal Source As LongLong, ByVal Owner As LongLong, ByVal Table As LongLong)
    Dim s As LongLong, old As LongLong, at As LongLong, g As Guid, places As LongLong, hr As Long
    If Source <> 0 Then
        SinkTable(0) = AddressOf SinkQuery: SinkTable(1) = AddressOf EnumAddRef: SinkTable(2) = AddressOf SinkRelease
        SinkTable(3) = AddressOf ComInfoCount: SinkTable(4) = AddressOf ComInfo: SinkTable(5) = AddressOf SinkIds
        SinkTable(6) = AddressOf SinkInvoke
        s = MemAlloc(64)
        MemLongLong(s) = VarPtr(SinkTable(0))
        MemLongLong(s + 8) = 1
        MemLongLong(s + 16) = Owner
        MemLongLong(s + 24) = Table
        g.Lo = &H101ABAB4B196B284^: g.Hi = &H071D3400AA009CB6^          ' IConnectionPointContainer
        hr = ComCall(Source, 0, VarPtr(g), VarPtr(places))
        If ProjectCarried Then If hr = RPC_E_WRONG_THREAD Then places = SysComQuery(Source, VarPtr(g)): If places <> 0 Then hr = 0
        If hr >= 0 Then
            hr = ComCall(places, 4, Table + 8, s + 32)
            ObjRelease places
        End If
        If hr < 0 Then MemFree s: RaiseNumber 459
    End If
    ' the old one is out before the new one comes in: a source may give it the free place (ADO; as VB6)
    at = VarPtr(SinkLists((Owner \ 16) And 255))
    SysLockEnterAt VarPtr(SinkLock)
    old = MemLongLong(at)
    Do While old <> 0
        If MemLongLong(old + 16) = Owner And MemLongLong(old + 24) = Table Then
            MemLongLong(at) = MemLongLong(old + 48)
            Exit Do
        End If
        at = old + 48
        old = MemLongLong(at)
    Loop
    SysLockLeaveAt VarPtr(SinkLock)
    If old <> 0 Then hr = ComCall(MemLongLong(old + 32), 6, MemLong(old + 40))
    If s <> 0 Then
        If ComCall(MemLongLong(s + 32), 5, s, s + 40) < 0 Then
            If old <> 0 Then If ComCall(MemLongLong(old + 32), 5, old, old + 40) >= 0 Then SinkKeep old, Owner
            ObjRelease MemLongLong(s + 32)
            hr = SinkRelease(s)
            RaiseNumber 459
        End If
        SinkKeep s, Owner
    End If
    If old = 0 Then Exit Sub
    ' a call that is on its way finds no object any more
    SysLockEnterAt old + 56
    MemLongLong(old + 16) = 0
    SysLockLeaveAt old + 56
    ObjRelease MemLongLong(old + 32)
    hr = SinkRelease(old)
End Sub

' Sink S into the list.
Private Sub SinkKeep(ByVal S As LongLong, ByVal Owner As LongLong)
    Dim at As LongLong
    at = VarPtr(SinkLists((Owner \ 16) And 255))
    SysLockEnterAt VarPtr(SinkLock)
    MemLongLong(S + 48) = MemLongLong(at)
    MemLongLong(at) = S
    SysLockLeaveAt VarPtr(SinkLock)
End Sub

Public Function SinkQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim lo As LongLong, hi As LongLong, t As LongLong
    MemLongLong(Out) = 0
    lo = MemLongLong(Iid): hi = MemLongLong(Iid + 8)
    t = MemLongLong(This + 24)
    If Not (hi = IID_TAIL And (lo = 0 Or lo = IID_DISPATCH)) Then
        If lo <> MemLongLong(t + 8) Or hi <> MemLongLong(t + 16) Then SinkQuery = E_NOINTERFACE: Exit Function
    End If
    MemLongLong(Out) = This
    SinkQuery = EnumAddRef(This) And 0
End Function

Public Function SinkRelease(ByVal This As LongLong) As Long
    SinkRelease = AtomicAdd(MemLongLong(This + 8), -1)
    If SinkRelease = 0 Then MemFree This
End Function

Public Function SinkIds(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Names As LongLong, ByVal Count As Long, ByVal Lcid As Long, _
    ByVal Ids As LongLong) As Long
    SinkIds = DISP_E_UNKNOWNNAME
End Function

Public Function SinkInvoke(ByVal This As LongLong, ByVal Id As Long, ByVal Iid As LongLong, ByVal Lcid As Long, ByVal Flags As Long, _
    ByVal Params As LongLong, ByVal Result As LongLong, ByVal Trouble1 As LongLong, ByVal WrongAt As LongLong) As Long
    Dim t As LongLong, k As LongLong, owner As LongLong
    t = MemLongLong(This + 24)
    For k = t + 24 To t + 24 + 16 * (MemLongLong(t) - 1) Step 16
        If MemLongLong(k) = Id Then
            SysLockEnterAt This + 56
            owner = MemLongLong(This + 16)
            If owner <> 0 Then If Not ObjTryAddRef(owner) Then owner = 0
            SysLockLeaveAt This + 56
            If owner = 0 Then Exit Function
            If Result <> 0 Then MemZero Result, 24
            If ProjectCarried Then
                SinkInvoke = ServeCarried(owner, MemLongLong(k + 8), Id, LK_METHOD, Params, 0, 0)
            Else
                SinkInvoke = Serve(owner, MemLongLong(k + 8), Id, LK_METHOD, Params, 0, 0)
            End If
            ObjRelease owner
            Exit Function
        End If
    Next
End Function

Public Sub ComTrouble(ByVal E As LongLong)
    Tell E
    ErrClear
End Sub

' The thread's error as an EXCEPINFO at E (0: the caller does not want to know).
Private Sub Tell(ByVal E As LongLong)
    Dim n As Long, s As String
    If E = 0 Then Exit Sub
    MemZero E, 64
    n = ErrNumber()
    If n >= 0 And n <= 65535 Then n = &H800A0000 Or n
    MemLong(E + 56) = n
    s = ErrSource()
    MemLongLong(E + 8) = NewText(StrPtr(s))
    s = ErrDescription()
    MemLongLong(E + 16) = NewText(StrPtr(s))
    s = ErrHelpFile()
    If s <> "" Then MemLongLong(E + 24) = NewText(StrPtr(s))
    MemLong(E + 32) = ErrHelpContext()
End Sub

' ---------------------------------------------------------------- IEnumVARIANT of a Collection's enumerator
' COM's own small object: +0 its vtable, +8 its count, +16 the CollectionEnum, which it holds.

Private EnumTable(0 To 6) As LongLong

Private Function NewEnum(ByVal E As LongLong) As LongLong
    ' (two threads at once write the same)
    EnumTable(0) = AddressOf EnumQuery: EnumTable(1) = AddressOf EnumAddRef: EnumTable(2) = AddressOf EnumRelease
    EnumTable(3) = AddressOf EnumNext: EnumTable(4) = AddressOf EnumSkip: EnumTable(5) = AddressOf EnumReset
    EnumTable(6) = AddressOf EnumClone
    NewEnum = MemAlloc(24)
    MemLongLong(NewEnum) = VarPtr(EnumTable(0))
    MemLongLong(NewEnum + 8) = 1
    MemLongLong(NewEnum + 16) = StartOf(E)
    ObjAddRef StartOf(E)
End Function

Public Function EnumQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    EnumQuery = E_NOINTERFACE
    If MemLongLong(Iid + 8) <> IID_TAIL Then Exit Function
    If MemLongLong(Iid) <> 0 And MemLongLong(Iid) <> IID_ENUMVARIANT Then Exit Function
    MemLongLong(Out) = This
    EnumQuery = EnumAddRef(This) And 0
End Function

Public Function EnumAddRef(ByVal This As LongLong) As Long
    EnumAddRef = AtomicAdd(MemLongLong(This + 8), 1)
End Function

Public Function EnumRelease(ByVal This As LongLong) As Long
    EnumRelease = AtomicAdd(MemLongLong(This + 8), -1)
    If EnumRelease > 0 Then Exit Function
    ObjRelease MemLongLong(This + 16)
    MemFree This
End Function

Public Function EnumNext(ByVal This As LongLong, ByVal Count As Long, ByVal Out As LongLong, ByVal Got As LongLong) As Long
    Dim n As Long, v As Box
    On Error GoTo Failed
    Do While n < Count
        If Not LateEnumNext(MemLongLong(This + 16), VarPtr(v)) Then EnumNext = 1: Exit Do
        If Out <> 0 Then
            MemZero Out + 24 * n, 24
            Outward Out + 24 * n, VarPtr(v)
        End If
        VarFree VarPtr(v)
        n = n + 1
    Loop
    If Got <> 0 Then MemLong(Got) = n
    Exit Function
Failed:
    VarFree VarPtr(v)
    EnumNext = &H8000FFFF
    ErrClear
End Function

Public Function EnumSkip(ByVal This As LongLong, ByVal Count As Long) As Long
    EnumSkip = EnumNext(This, Count, 0, 0)
End Function

Public Function EnumReset(ByVal This As LongLong) As Long
    EnumReset = E_NOTIMPL
End Function

Public Function EnumClone(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    EnumClone = E_NOTIMPL
End Function
