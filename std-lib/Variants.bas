Attribute VB_Name = "Variants"
' What the compiler calls for Variants (compiler/DESIGN.md "Variants"). A Variant is 24 bytes, laid out as the
' Windows x64 VARIANT: +0 the type word (VT_*), +8 the value. Every V, Dst and Src here is its address.
' A String is the Variant's own copy, an object is counted, an array is the Variant's own. An array or a user-defined
' type has the type info of its elements or of itself at +16 (VariantArrays.bas).
Option Explicit

Public HostTypeName As LongLong          ' Hosts.TypeNameOf, once the program has an ActiveX control that the compiler did not know

Private Const VT_EMPTY As Long = 0
Private Const VT_NULL As Long = 1
Private Const VT_INTEGER As Long = 2
Private Const VT_LONG As Long = 3
Private Const VT_SINGLE As Long = 4
Private Const VT_DOUBLE As Long = 5
Private Const VT_CURRENCY As Long = 6
Private Const VT_DATE As Long = 7
Private Const VT_STRING As Long = 8
Private Const VT_OBJECT As Long = 9
Private Const VT_ERROR As Long = 10
Private Const VT_BOOLEAN As Long = 11
Private Const VT_VARIANT As Long = 12
Private Const VT_DECIMAL As Long = 14
Private Const VT_BYTE As Long = 17
Private Const VT_LONGLONG As Long = 20
Private Const VT_LONG128 As Long = 128
Private Const VT_RECORD As Long = 36         ' a user-defined type: +8 its own copy, +16 its type info
Private Const VT_ARRAY As Long = 8192
Private Const VT_BYREF As Long = 16384       ' refers to a variable of the caller (VariantRefs.bas)

Private Const AD_LOCKS As Long = 16          ' in an array's descriptor (Runtime, "arrays")

Private Const VAR_SIZE As Long = 24
Private Type ErrRoom                       ' for Runtime.ErrSave
    A(0 To 5) As LongLong
End Type
Private Const CI_DEFAULT As Long = 40       ' in a class info: the procedure that gives the default value, or 0 (1: it needs arguments)

' Room for a Variant of a procedure here.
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

' The type word, without the mark of a typed operand (&H8000).
Private Function VtOf(ByVal V As LongLong) As Long
    VtOf = MemInteger(V) And &H7FFF&
End Function

' ---------------------------------------------------------------- free, copy, Let, Set

' Frees what the Variant holds and makes it Empty (it is Empty before its value goes: freeing an object may
' run a Class_Terminate that reads it).
Public Sub VarFree(ByVal V As LongLong)
    Dim t As Long, p As LongLong, info As LongLong
    t = VtOf(V)
    p = MemLongLong(V + 8)
    info = MemLongLong(V + 16)
    MemLongLong(V) = 0
    MemLongLong(V + 8) = 0
    MemLongLong(V + 16) = 0
    If (t And VT_BYREF) <> 0 Then
        If info = -1 Then info = AtomicAdd(MemLongLong(p + AD_LOCKS), -1)       ' VariantArrays.ArrHold
        Exit Sub
    End If
    If p = 0 Or (t <> VT_STRING And t <> VT_OBJECT And t < VT_RECORD) Or t = VT_LONG128 Then Exit Sub
    If t = VT_STRING Then
        StrFree p
    ElseIf t = VT_OBJECT Then
        ObjRelease p
    ElseIf t >= VT_ARRAY Then
        ArrFree p
    Else
        RecFree p, info
    End If
End Sub

' Dst (which holds nothing) becomes a copy of Src: a String or array copied, an object counted; of a reference the value.
Public Sub VarCopy(ByVal Dst As LongLong, ByVal Src As LongLong)
    Dim t As Long, p As LongLong, b As Box
    t = VtOf(Src)
    If (t And VT_BYREF) <> 0 Then
        Src = VarView(Src, VarPtr(b))
        t = VtOf(Src)
    End If
    p = MemLongLong(Src + 8)
    If p <> 0 Then
        If t = VT_STRING Then
            p = StrCopy(p)
        ElseIf t = VT_OBJECT Then
            ObjAddRef p
        ElseIf t >= VT_ARRAY Then
            p = ArrCopy(p)
        ElseIf t = VT_RECORD Then
            p = RecordCopy(p, MemLongLong(Src + 16))
        End If
    End If
    MemLongLong(Dst) = MemLongLong(Src)
    MemInteger(Dst) = t
    MemLongLong(Dst + 8) = p
    MemLongLong(Dst + 16) = MemLongLong(Src + 16)
End Sub

' A copy of the user-defined type at P.
Private Function RecordCopy(ByVal P As LongLong, ByVal Info As LongLong) As LongLong
    Dim r As LongLong
    If StackIsLow() Then RaiseNumber 28
    r = RecAlloc(Info)
    On Error GoTo Failed
    UdtAssign r, P, Info
    RecordCopy = r
    Exit Function
Failed:
    RecFree r, Info
    RaisePending
End Function

' Error 10 when V holds an array that is locked: an element of it is a ByRef argument, or a For Each reads it.
Public Sub VarCheckChange(ByVal V As LongLong)
    Dim d As LongLong
    If VtOf(V) < VT_ARRAY Then Exit Sub
    d = MemLongLong(V + 8)
    If d = 0 Then Exit Sub
    If MemLongLong(d + AD_LOCKS) <> 0 Then RaiseNumber 10
End Sub

' Dst = Src where Src is a temporary: its contents move, then Dst's old contents are freed. Error 10 (nothing changes)
' when Dst holds a locked array.
Public Sub VarMove(ByVal Dst As LongLong, ByVal Src As LongLong)
    Dim old As Box, w As LongLong, p As LongLong, t As Long
    w = MemLongLong(Dst)
    p = MemLongLong(Dst + 8)
    t = w And &H7FFF&
    If t >= VT_RECORD Then
        VarCheckChange Dst
        old.More = MemLongLong(Dst + 16)
    End If
    MemLongLong(Dst) = MemLongLong(Src)
    MemLongLong(Dst + 8) = MemLongLong(Src + 8)
    MemLongLong(Dst + 16) = MemLongLong(Src + 16)
    MemLongLong(Src) = 0
    MemLongLong(Src + 8) = 0
    MemLongLong(Src + 16) = 0
    If t <> VT_STRING And t <> VT_OBJECT And t < VT_RECORD Then Exit Sub
    old.Word = w
    old.Value = p
    VarFree VarPtr(old)
End Sub

' Dst = Src (Let): an object gives the value of its default member.
Public Sub VarLet(ByVal Dst As LongLong, ByVal Src As LongLong)
    Dim t As Box
    If VtOf(Src) = VT_OBJECT Then VarDefault Src, VarPtr(t) Else VarCopy VarPtr(t), Src
    VarMove Dst, VarPtr(t)
End Sub

' The same where Src is a temporary (left Empty).
Public Sub VarLetMove(ByVal Dst As LongLong, ByVal Src As LongLong)
    Dim t As Box
    If VtOf(Src) = VT_OBJECT Then
        VarDefault Src, VarPtr(t)
        VarFree Src
        VarMove Dst, VarPtr(t)
    Else
        VarMove Dst, Src
    End If
End Sub

' Set Dst = Src between Variants: Src must hold an object (error 424).
Public Sub VarSet(ByVal Dst As LongLong, ByVal Src As LongLong)
    Dim t As Box
    If VtOf(Src) <> VT_OBJECT Then RaiseNumber 424
    VarCopy VarPtr(t), Src
    VarMove Dst, VarPtr(t)
End Sub

' Set Dst = an object: Obj, counted by the caller, is the Variant's from now on (0: Nothing).
Public Sub VarSetObject(ByVal Dst As LongLong, ByVal Obj As LongLong)
    Dim t As Box
    t.Word = VT_OBJECT
    t.Value = Obj
    VarMove Dst, VarPtr(t)
End Sub

' The object V holds, borrowed (0 for Nothing); error 424 when it holds none.
Public Function VarNeedObject(ByVal V As LongLong) As LongLong
    If VtOf(V) <> VT_OBJECT Then RaiseNumber 424
    VarNeedObject = MemLongLong(V + 8)
End Function

' TypeOf V Is a class: False when V holds no object, error 91 for Nothing.
Public Function VarIsClass(ByVal V As LongLong, ByVal ClassInfo As LongLong) As Boolean
    If VtOf(V) <> VT_OBJECT Then Exit Function
    If MemLongLong(V + 8) = 0 Then RaiseNumber 91
    VarIsClass = ObjCast(MemLongLong(V + 8), ClassInfo) <> 0
    If ProjectCarried Then InsideDone
End Function

' Set x = V for a variable of a class: the object's pointer for that class (counted; 0 for Nothing). Error 424
' when V holds no object, 13 when the object is of another class.
Public Function VarToObject(ByVal V As LongLong, ByVal ClassInfo As LongLong) As LongLong
    Dim p As LongLong
    If VtOf(V) <> VT_OBJECT Then RaiseNumber 424
    p = MemLongLong(V + 8)
    If p = 0 Then Exit Function
    If MemLongLong(ClassInfo + 8) = -2 Or ServeStand <> 0 Then VarToObject = ObjAsk(p, ClassInfo): Exit Function
    p = ObjCast(p, ClassInfo)
    If p = 0 Then RaiseNumber 13
    ObjAddRef p
    VarToObject = p
    If ProjectCarried Then InsideDone
End Function

' ---------------------------------------------------------------- the default value of an object

' Out (which holds nothing) gets the value of the default member of the object V holds; when that is an object
' too, its default value, and so on. Nothing: error 91; no default member: error 438.
Public Sub VarDefault(ByVal V As LongLong, ByVal Out As LongLong)
    Dim t As Box, p As LongLong, ci As LongLong, fn As LongLong, depth As Long
    VarCopy VarPtr(t), V
    On Error GoTo Failed
    Do While VtOf(VarPtr(t)) = VT_OBJECT
        p = t.Value
        If p = 0 Then RaiseNumber 91
        depth = depth + 1
        If depth > 1000 Then RaiseNumber 28       ' an object that gives itself
        If ObjForeign(p) Then
            MemZero Out, VAR_SIZE
            SysComDefault p, 3, 0, 0, 0, Out
        Else
            p = p - MemLongLong(MemLongLong(p) - 8)
            ci = MemLongLong(MemLongLong(p) - 16)
            fn = MemLongLong(ci + CI_DEFAULT)
            If fn = 0 Then
                p = ObjInside(p)
                If p = 0 Then RaiseNumber 438
                fn = MemLongLong(MemLongLong(MemLongLong(p) - 16) + CI_DEFAULT)
                If fn = 0 Then RaiseNumber 438
            End If
            If fn = 1 Then RaiseNumber 450
            MemZero Out, VAR_SIZE
            ObjDefault fn, p, Out
            If ProjectCarried Then InsideDone
        End If
        VarMove VarPtr(t), Out
    Loop
    VarMove Out, VarPtr(t)
    Exit Sub
Failed:
    If ProjectCarried Then InsideDone
    VarFree VarPtr(t)
    RaisePending
End Sub

' ---------------------------------------------------------------- to a typed value
' Explicit is 1 for the conversion functions (CInt, CStr ...), which take an Error value as its number; everywhere
' else it is error 13. Null is error 94.

' The number of an Error value: n of CVErr(n), 448 for a missing argument, any other code as it is.
Private Function ErrorNumber(ByVal V As LongLong) As Long
    Dim n As Long
    n = MemLong(V + 8)
    If (n And &HFFFF0000) = &H800A0000 Then
        n = n And 65535
    ElseIf n = &H80020004 Then
        n = 448
    End If
    ErrorNumber = n
End Function

Private Function DoubleAt(ByVal P As LongLong) As Double
    Dim d As Double
    MemLongLong(VarPtr(d)) = MemLongLong(P)
    DoubleAt = d
End Function

Private Function SingleAt(ByVal P As LongLong) As Single
    Dim f As Single
    MemLong(VarPtr(f)) = MemLong(P)
    SingleAt = f
End Function

Private Function CurrencyAt(ByVal P As LongLong) As Currency
    Dim c As Currency
    MemLongLong(VarPtr(c)) = MemLongLong(P)
    CurrencyAt = c
End Function

' The Decimal in the Variant at V (which has 14 as its type word): the same 16 bytes without the word.
Private Function DecimalAt(ByVal V As LongLong) As Decimal
    Dim d As Decimal
    MemLongLong(VarPtr(d)) = MemLongLong(V) - VT_DECIMAL
    MemLongLong(VarPtr(d) + 8) = MemLongLong(V + 8)
    DecimalAt = d
End Function

' A whole number for a target of Bits bits (8: a Byte); the caller checks the range. True is 255 for a Byte.
Public Function VarToWhole(ByVal V As LongLong, ByVal Bits As Long, ByVal Explicit As Long) As LongLong
    Select Case VtOf(V)
    Case VT_EMPTY
    Case VT_NULL: RaiseNumber 94
    Case VT_INTEGER: VarToWhole = MemInteger(V + 8)
    Case VT_LONG: VarToWhole = MemLong(V + 8)
    Case VT_LONGLONG: VarToWhole = MemLongLong(V + 8)
    Case VT_BYTE: VarToWhole = MemByte(V + 8)
    Case VT_BOOLEAN
        VarToWhole = MemInteger(V + 8)
        If Bits = 8 Then VarToWhole = VarToWhole And 255
    Case VT_SINGLE: VarToWhole = SingleAt(V + 8)
    Case VT_DOUBLE, VT_DATE: VarToWhole = DoubleAt(V + 8)
    Case VT_CURRENCY: VarToWhole = CurToWhole(MemLongLong(V + 8))
    Case VT_DECIMAL: VarToWhole = DecToUnits(DecimalAt(V), 0)
    Case VT_LONG128: VarToWhole = MemLong128(V + 8)
    Case VT_STRING
        If Bits = 8 Then Bits = 16
        VarToWhole = StrToInteger(MemLongLong(V + 8), Bits)
    Case VT_OBJECT: VarToWhole = ObjToWhole(V, Bits, Explicit)
    Case VT_ERROR
        If Explicit = 0 Then RaiseNumber 13
        VarToWhole = ErrorNumber(V)
    Case Else: RaiseNumber 13
    End Select
End Function

Public Function VarToLong128(ByVal V As LongLong, ByVal Explicit As Long) As Long128
    Select Case VtOf(V)
    Case VT_LONG128: VarToLong128 = MemLong128(V + 8)
    Case VT_STRING: VarToLong128 = L128FromText(MemLongLong(V + 8))
    Case VT_SINGLE: VarToLong128 = L128FromDouble(SingleAt(V + 8))
    Case VT_DOUBLE, VT_DATE: VarToLong128 = L128FromDouble(DoubleAt(V + 8))
    Case VT_DECIMAL: VarToLong128 = L128FromDecimal(DecimalAt(V))
    Case VT_OBJECT: VarToLong128 = ObjToLong128(V, Explicit)
    Case Else: VarToLong128 = VarToWhole(V, 64, Explicit)
    End Select
End Function

Private Function ObjToLong128(ByVal V As LongLong, ByVal Explicit As Long) As Long128
    Dim t As Box
    VarDefault V, VarPtr(t)
    On Error GoTo Failed
    ObjToLong128 = VarToLong128(VarPtr(t), Explicit)
    VarFree VarPtr(t)
    Exit Function
Failed:
    VarFree VarPtr(t)
    RaisePending
End Function

Private Function ObjToWhole(ByVal V As LongLong, ByVal Bits As Long, ByVal Explicit As Long) As LongLong
    Dim t As Box
    VarDefault V, VarPtr(t)
    On Error GoTo Failed
    ObjToWhole = VarToWhole(VarPtr(t), Bits, Explicit)
    VarFree VarPtr(t)
    Exit Function
Failed:
    VarFree VarPtr(t)
    RaisePending
End Function

' A Double; for a Single (IsSingle) text is rounded once, to the nearest Single, as the caller's narrowing expects.
Public Function VarToDouble(ByVal V As LongLong, ByVal IsSingle As Boolean, ByVal Explicit As Long) As Double
    Dim bits As LongLong
    Select Case VtOf(V)
    Case VT_EMPTY
    Case VT_NULL: RaiseNumber 94
    Case VT_INTEGER, VT_BOOLEAN: VarToDouble = MemInteger(V + 8)
    Case VT_LONG: VarToDouble = MemLong(V + 8)
    Case VT_LONGLONG
        If IsSingle Then VarToDouble = CSng(MemLongLong(V + 8)) Else VarToDouble = MemLongLong(V + 8)
    Case VT_BYTE: VarToDouble = MemByte(V + 8)
    Case VT_SINGLE: VarToDouble = SingleAt(V + 8)
    Case VT_DOUBLE, VT_DATE: VarToDouble = DoubleAt(V + 8)
    Case VT_CURRENCY
        If IsSingle Then VarToDouble = CurToSingle(MemLongLong(V + 8)) Else VarToDouble = CurToDouble(MemLongLong(V + 8))
    Case VT_DECIMAL: VarToDouble = DecToDouble(DecimalAt(V), IsSingle)
    Case VT_LONG128: VarToDouble = L128ToDouble(MemLong128(V + 8), IsSingle)
    Case VT_STRING
        bits = StrToDouble(MemLongLong(V + 8), IsSingle)
        VarToDouble = DoubleAt(VarPtr(bits))
    Case VT_OBJECT: VarToDouble = ObjToDouble(V, IsSingle, Explicit)
    Case VT_ERROR
        If Explicit = 0 Then RaiseNumber 13
        VarToDouble = ErrorNumber(V)
    Case Else: RaiseNumber 13
    End Select
End Function

Private Function ObjToDouble(ByVal V As LongLong, ByVal IsSingle As Boolean, ByVal Explicit As Long) As Double
    Dim t As Box
    VarDefault V, VarPtr(t)
    On Error GoTo Failed
    ObjToDouble = VarToDouble(VarPtr(t), IsSingle, Explicit)
    VarFree VarPtr(t)
    Exit Function
Failed:
    VarFree VarPtr(t)
    RaisePending
End Function

' A Date, as its Double: error 13 for a number that is none.
Public Function VarToDate(ByVal V As LongLong, ByVal Explicit As Long) As Double
    Select Case VtOf(V)
    Case VT_DATE: VarToDate = DoubleAt(V + 8)
    Case VT_STRING: VarToDate = StrToDate(MemLongLong(V + 8))
    Case VT_OBJECT: VarToDate = ObjToDate(V, Explicit)
    Case Else
        VarToDate = VarToDouble(V, False, Explicit)
        If Not DateInRange(VarToDate) Then RaiseNumber 13
    End Select
End Function

Private Function ObjToDate(ByVal V As LongLong, ByVal Explicit As Long) As Double
    Dim t As Box
    VarDefault V, VarPtr(t)
    On Error GoTo Failed
    ObjToDate = VarToDate(VarPtr(t), Explicit)
    VarFree VarPtr(t)
    Exit Function
Failed:
    VarFree VarPtr(t)
    RaisePending
End Function

' The units (1/10000) of a Currency.
Public Function VarToCurrency(ByVal V As LongLong, ByVal Explicit As Long) As LongLong
    Dim n As LongLong
    Select Case VtOf(V)
    Case VT_CURRENCY: VarToCurrency = MemLongLong(V + 8)
    Case VT_STRING: VarToCurrency = StrToCurrency(MemLongLong(V + 8))
    Case VT_SINGLE: VarToCurrency = CurFromDouble(SingleAt(V + 8))
    Case VT_DOUBLE, VT_DATE: VarToCurrency = CurFromDouble(DoubleAt(V + 8))
    Case VT_DECIMAL: VarToCurrency = DecToUnits(DecimalAt(V), 4)
    Case VT_OBJECT: VarToCurrency = ObjToCurrency(V, Explicit)
    Case Else
        n = VarToWhole(V, 64, Explicit)
        If n > 922337203685477^ Or n < -922337203685477^ Then RaiseNumber 6
        VarToCurrency = n * 10000
    End Select
End Function

Private Function ObjToCurrency(ByVal V As LongLong, ByVal Explicit As Long) As LongLong
    Dim t As Box
    VarDefault V, VarPtr(t)
    On Error GoTo Failed
    ObjToCurrency = VarToCurrency(VarPtr(t), Explicit)
    VarFree VarPtr(t)
    Exit Function
Failed:
    VarFree VarPtr(t)
    RaisePending
End Function

Public Function VarToDecimal(ByVal V As LongLong, ByVal Explicit As Long) As Decimal
    Select Case VtOf(V)
    Case VT_DECIMAL: VarToDecimal = DecimalAt(V)
    Case VT_STRING: VarToDecimal = DecFromText(MemLongLong(V + 8))
    Case VT_SINGLE: VarToDecimal = SingleAt(V + 8)
    Case VT_DOUBLE, VT_DATE: VarToDecimal = DoubleAt(V + 8)
    Case VT_CURRENCY: VarToDecimal = CurrencyAt(V + 8)
    Case VT_LONG128: VarToDecimal = L128ToDecimal(MemLong128(V + 8))
    Case VT_OBJECT: VarToDecimal = ObjToDecimal(V, Explicit)
    Case Else: VarToDecimal = VarToWhole(V, 64, Explicit)
    End Select
End Function

Private Function ObjToDecimal(ByVal V As LongLong, ByVal Explicit As Long) As Decimal
    Dim t As Box
    VarDefault V, VarPtr(t)
    On Error GoTo Failed
    ObjToDecimal = VarToDecimal(VarPtr(t), Explicit)
    VarFree VarPtr(t)
    Exit Function
Failed:
    VarFree VarPtr(t)
    RaisePending
End Function

' A Boolean. NullIsFalse 1: a condition (If v Then), where Null counts as False.
Public Function VarToBoolean(ByVal V As LongLong, ByVal Explicit As Long, ByVal NullIsFalse As Long) As Boolean
    Dim d As Double
    Select Case VtOf(V)
    Case VT_NULL
        If NullIsFalse = 0 Then RaiseNumber 94
    Case VT_SINGLE
        d = SingleAt(V + 8)
        VarToBoolean = (d <> 0)
    Case VT_DOUBLE, VT_DATE
        d = DoubleAt(V + 8)
        VarToBoolean = (d <> 0)
    Case VT_CURRENCY: VarToBoolean = (MemLongLong(V + 8) <> 0)
    Case VT_DECIMAL: VarToBoolean = DecimalAt(V)
    Case VT_LONG128: VarToBoolean = (MemLong128(V + 8) <> 0)
    Case VT_STRING: VarToBoolean = StrToBoolean(MemLongLong(V + 8))
    Case VT_OBJECT: VarToBoolean = ObjToBoolean(V, Explicit, NullIsFalse)
    Case Else: VarToBoolean = (VarToWhole(V, 64, Explicit) <> 0)
    End Select
End Function

Private Function ObjToBoolean(ByVal V As LongLong, ByVal Explicit As Long, ByVal NullIsFalse As Long) As Boolean
    Dim t As Box
    VarDefault V, VarPtr(t)
    On Error GoTo Failed
    ObjToBoolean = VarToBoolean(VarPtr(t), Explicit, NullIsFalse)
    VarFree VarPtr(t)
    Exit Function
Failed:
    VarFree VarPtr(t)
    RaisePending
End Function

' A new String (the caller owns it) with the text of the value.
Public Function VarToStr(ByVal V As LongLong, ByVal Explicit As Long) As LongLong
    Dim d As Double, n As LongLong, w As LongLong
    Select Case VtOf(V)
    Case VT_EMPTY
    Case VT_NULL: RaiseNumber 94
    Case VT_STRING: If MemLongLong(V + 8) <> 0 Then VarToStr = StrCopy(MemLongLong(V + 8))
    Case VT_BOOLEAN: VarToStr = StrFromBoolean(MemInteger(V + 8) <> 0)
    Case VT_SINGLE
        d = SingleAt(V + 8)
        VarToStr = StrFromDouble(MemLongLong(VarPtr(d)), 7)
    Case VT_DOUBLE: VarToStr = StrFromDouble(MemLongLong(V + 8), 15)
    Case VT_CURRENCY: VarToStr = StrFromCurrency(MemLongLong(V + 8))
    Case VT_DATE: VarToStr = StrFromDate(DoubleAt(V + 8))
    Case VT_DECIMAL: VarToStr = DecToStr(DecimalAt(V))
    Case VT_LONG128: VarToStr = L128ToStr(MemLong128(V + 8))
    Case VT_OBJECT: VarToStr = ObjToStr(V, Explicit)
    Case VT_ERROR
        If Explicit = 0 Then RaiseNumber 13
        n = StrFromLongLong(ErrorNumber(V))
        On Error GoTo Failed
        VarToStr = StrConcat(StrPtr("Error "), n)
        StrFree n
    Case VT_INTEGER, VT_LONG, VT_LONGLONG, VT_BYTE
        w = VarToWhole(V, 64, 0)
        VarToStr = StrFromLongLong(w)
    Case VT_ARRAY + VT_BYTE: VarToStr = StrFromBytes(MemLongLong(V + 8))
    Case Else: RaiseNumber 13
    End Select
    Exit Function
Failed:
    StrFree n
    RaisePending
End Function

Private Function ObjToStr(ByVal V As LongLong, ByVal Explicit As Long) As LongLong
    Dim t As Box
    VarDefault V, VarPtr(t)
    On Error GoTo Failed
    ObjToStr = VarToStr(VarPtr(t), Explicit)
    VarFree VarPtr(t)
    Exit Function
Failed:
    VarFree VarPtr(t)
    RaisePending
End Function

' ---------------------------------------------------------------- what a Variant holds

' CVErr(Number): error 5 outside 0 to 65535.
Public Sub VarError(ByVal Out As LongLong, ByVal Number As Long)
    If Number < 0 Or Number > 65535 Then RaiseNumber 5
    MemZero Out, VAR_SIZE
    MemInteger(Out) = VT_ERROR
    MemLong(Out + 8) = &H800A0000 Or Number
End Sub

' VarType: for an object the type of its default value, 9 for Nothing or an object without one.
Public Function VarTypeNumber(ByVal V As LongLong) As Long
    Dim t As Box, p As LongLong, keep As ErrRoom
    VarTypeNumber = VtOf(V)
    If VarTypeNumber <> VT_OBJECT Then Exit Function
    p = MemLongLong(V + 8)
    If p = 0 Then Exit Function
    If ObjForeign(p) Then
        ErrSave VarPtr(keep)          ' the program's Err stays as it is
        If ForeignDefault(V, VarPtr(t)) Then
            VarTypeNumber = VtOf(VarPtr(t))
            VarFree VarPtr(t)
        End If
        ErrRestore VarPtr(keep)
        Exit Function
    End If
    p = p - MemLongLong(MemLongLong(p) - 8)
    If MemLongLong(MemLongLong(MemLongLong(p) - 16) + CI_DEFAULT) = 0 Then p = ObjInside(p): If p = 0 Then Exit Function
    If ProjectCarried Then
        p = MemLongLong(MemLongLong(MemLongLong(p) - 16) + CI_DEFAULT)
        InsideDone
        If p <= 1 Then Exit Function
    Else
        If MemLongLong(MemLongLong(MemLongLong(p) - 16) + CI_DEFAULT) <= 1 Then Exit Function
    End If
    VarDefault V, VarPtr(t)
    VarTypeNumber = VtOf(VarPtr(t))
    VarFree VarPtr(t)
End Function

' Out (which holds nothing) gets the default value of the object of another program in V. False when it gives none.
Private Function ForeignDefault(ByVal V As LongLong, ByVal Out As LongLong) As Boolean
    On Error GoTo Failed
    VarDefault V, Out
    ForeignDefault = True
Failed:
End Function

' TypeName: an object gives the name of its class.
Public Function VarTypeText(ByVal V As LongLong) As String
    Dim p As LongLong, n As LongLong
    If VtOf(V) = VT_OBJECT Then
        p = MemLongLong(V + 8)
        If p = 0 Then VarTypeText = "Nothing": Exit Function
        If ObjForeign(p) Then n = SysComInner(p): If n <> 0 Then p = n
        p = ObjReal(p)
        If ObjForeign(p) Then VarTypeText = SysComTypeName(p): Exit Function
        p = p - MemLongLong(MemLongLong(p) - 8)
        VarTypeText = StrTake(StrCopy(MemLongLong(MemLongLong(MemLongLong(p) - 16))))
        If HostTypeName <> 0 Then If VarTypeText = "HostControl" Then VarTypeText = "": n = ComCall(HostTypeName, -1, p, VarPtr(VarTypeText))
        Exit Function
    End If
    If VtOf(V) >= VT_ARRAY Then
        VarTypeText = TypeWord(VtOf(V) - VT_ARRAY, MemLongLong(V + 16)) & "()"
    Else
        VarTypeText = TypeWord(VtOf(V), MemLongLong(V + 16))
    End If
End Function

Private Function TypeWord(ByVal Vt As Long, ByVal Info As LongLong) As String
    Select Case Vt
    Case VT_RECORD: TypeWord = StrTake(StrCopy(MemLongLong(Info + 16)))
    Case VT_EMPTY: TypeWord = "Empty"
    Case VT_NULL: TypeWord = "Null"
    Case VT_INTEGER: TypeWord = "Integer"
    Case VT_LONG: TypeWord = "Long"
    Case VT_SINGLE: TypeWord = "Single"
    Case VT_DOUBLE: TypeWord = "Double"
    Case VT_CURRENCY: TypeWord = "Currency"
    Case VT_DATE: TypeWord = "Date"
    Case VT_STRING: TypeWord = "String"
    Case VT_OBJECT: TypeWord = "Object"
    Case VT_ERROR: TypeWord = "Error"
    Case VT_BOOLEAN: TypeWord = "Boolean"
    Case VT_VARIANT: TypeWord = "Variant"
    Case VT_DECIMAL: TypeWord = "Decimal"
    Case VT_BYTE: TypeWord = "Byte"
    Case VT_LONGLONG: TypeWord = "LongLong"
    Case VT_LONG128: TypeWord = "Long128"
    Case Else: RaiseNumber 458
    End Select
End Function

' IsDate; an object by its default value (one that cannot be read is no date).
Public Function VarIsDate(ByVal V As LongLong) As Boolean
    Dim t As Box, e As ErrBox, day As LongLong, secs As LongLong
    Select Case VtOf(V)
    Case VT_DATE: VarIsDate = True
    Case VT_STRING: VarIsDate = DateRead(MemLongLong(V + 8), day, secs)
    Case VT_OBJECT
        ErrSave VarPtr(e)
        On Error GoTo NotOne
        VarDefault V, VarPtr(t)
        VarIsDate = VarIsDate(VarPtr(t))
        VarFree VarPtr(t)
        GoTo Done
    End Select
    Exit Function
NotOne:
    Resume Done
Done:
    TerminateEnd 0, VarPtr(e)       ' the program's Err as it was
End Function

' IsNumeric: a number, a Boolean or Empty; text that reads as a Double; an object by its default value (one
' that cannot be read is not numeric).
Public Function VarIsNumeric(ByVal V As LongLong) As Boolean
    Dim t As Box, d As LongLong, e As ErrBox
    Select Case VtOf(V)
    Case VT_EMPTY, VT_INTEGER, VT_LONG, VT_SINGLE, VT_DOUBLE, VT_CURRENCY, VT_BOOLEAN, VT_DECIMAL, VT_BYTE, VT_LONGLONG, VT_LONG128
        VarIsNumeric = True
    Case VT_STRING
        ErrSave VarPtr(e)
        On Error GoTo NotOne
        d = StrToDouble(MemLongLong(V + 8), False)
        VarIsNumeric = True
        GoTo Done
    Case VT_OBJECT
        ErrSave VarPtr(e)
        On Error GoTo NotOne
        VarDefault V, VarPtr(t)
        VarIsNumeric = VarIsNumeric(VarPtr(t))
        VarFree VarPtr(t)
        GoTo Done
    End Select
    Exit Function
NotOne:
    Resume Done
Done:
    TerminateEnd 0, VarPtr(e)       ' the program's Err as it was
End Function
