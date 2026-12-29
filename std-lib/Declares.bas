Attribute VB_Name = "Declares"
' Arguments and results of a program's Declares that the other side sees in another form (vb6-lang/00-foundations.md "Strings passed
' to Declare'd functions", compiler/DESIGN.md "Declares in programs"): Strings, Types that hold Strings, and whole arrays.
' The system's side (the encoding, the memory a callee may free) is in SysDeclare of win-lib and lin-lib.
Option Explicit

' What one call has converted hangs in a list, which the call's temporary slot holds: DeclText and DeclPlace add to it before the
' call, DeclBack takes everything back into the variables after it, DeclFree frees it (also when something failed in between).
Private Const DN_NEXT As Long = 0
Private Const DN_BACK As Long = 8       ' the address of the variable it goes back to (0: nowhere)
Private Const DN_FIX As Long = 16       ' the units of a String * n there (0: a String)
Private Const DN_DESC As Long = 24      ' how the value looks (0: the text of a ByVal String)
Private Const DN_BYTES As Long = 32     ' how many bytes the text has
Private Const DN_WIDE As Long = 40      ' 1: a text of a Declare Unicode
Private Const DN_DATA As Long = 48      ' the text (with its length as a BSTR has it, in the 4 bytes before), or the value

' How a value looks on both sides, written by the compiler (CodeGen.NarrowDesc)
Private Const ND_KIND As Long = 0       ' 1 plain bytes, 2 a String, 3 a String * n, 4 a Type, 5 a dynamic array, 6 a String as UTF-16
Private Const ND_WIDE As Long = 8       ' its size here
Private Const ND_NARROW As Long = 16    ' its size there
Private Const ND_EXTRA As Long = 24     ' 3: n. 5: the type word of the elements
Private Const ND_COUNT As Long = 32     ' how many parts follow, 40 bytes each
Private Const ND_PARTS As Long = 40
' a part of a Type: where it is here and there, how many of it one after the other, and how one looks (0: plain bytes);
' the one part of an array: the kind of its elements for ArrNew, 0, 0, how one looks, and their type info
Private Const NP_HERE As Long = 0
Private Const NP_THERE As Long = 8
Private Const NP_COUNT As Long = 16
Private Const NP_DESC As Long = 24
Private Const NP_INFO As Long = 32
Private Const NP_SIZE As Long = 40

' ---------------------------------------------------------------- VB6's runtime library

' The procedures of msvbvm60 for Strings, objects and Variants in memory (vb6-lang/30-runtime-helpers.md "Memory access"), by What:
' 1 GetMemStr, 2 GetMemObj, 3 GetMemVar (A is copied to B, whose old String or object is not freed), 4 PutMemStr, 5 PutMemObj,
' 6 PutMemVar, 7 SetMemObj, 8 SetMemVar (the variable at A gets B). The compiler makes those for numbers itself.
Public Sub DeclMemory(ByVal What As Long, ByVal A As LongLong, ByVal B As LongLong)
    Dim old As LongLong, p As LongLong, t As Variant
    Select Case What
    Case 1
        p = MemLongLong(A)
        If p <> 0 Then p = StrCopy(p)
        MemLongLong(B) = p
    Case 2
        p = MemLongLong(A)
        If p <> 0 Then ObjAddRef p
        MemLongLong(B) = p
    Case 3
        VarCopy VarPtr(t), A
        VarMove B, VarPtr(t)
    Case 4
        If B = 0 Then p = StrAlloc(0) Else p = StrCopy(B)
        old = MemLongLong(A)
        MemLongLong(A) = p
        StrFree old
    Case 5
        VarLet VarPtr(t), B
        VarDefaultLet MemLongLong(A), VarPtr(t)
    Case 6
        VarLet A, B
    Case 7
        If B <> 0 Then ObjAddRef B
        old = MemLongLong(A)
        MemLongLong(A) = B
        If old <> 0 Then ObjRelease old
    Case 8
        VarSet A, B
    End Select
End Sub

' ---------------------------------------------------------------- text

' How many bytes the Units characters at Text take.
Private Function NarrowBytes(ByVal Text As LongLong, ByVal Units As LongLong) As LongLong
    Dim k As LongLong
    Do While k < Units
        If (MemInteger(Text + k * 2) And &HFF80) <> 0 Then NarrowBytes = SysNarrowEncode(Text, Units, 0, 0): Exit Function
        k = k + 1
    Loop
    NarrowBytes = Units
End Function

' Writes them at Dest, which has room for Bytes (NarrowBytes).
Private Sub Narrow(ByVal Text As LongLong, ByVal Units As LongLong, ByVal Dest As LongLong, ByVal Bytes As LongLong)
    Dim k As LongLong, u As Integer
    If Bytes = Units Then
        Do While k < Units
            u = MemInteger(Text + k * 2)
            If (u And &HFF80) <> 0 Then Exit Do
            MemByte(Dest + k) = u
            k = k + 1
        Loop
        If k = Units Then Exit Sub
    End If
    k = SysNarrowEncode(Text, Units, Dest, Bytes)
End Sub

' A new String with the characters of the Bytes bytes at Source.
Private Function Widened(ByVal Source As LongLong, ByVal Bytes As LongLong) As LongLong
    Dim r As LongLong, k As LongLong, n As LongLong, b As Integer, s As LongLong
    r = StrAlloc(Bytes * 2)
    Do While k < Bytes
        b = MemByte(Source + k)
        If b > 127 Then Exit Do
        MemInteger(r + k * 2) = b
        k = k + 1
    Loop
    If k < Bytes Then
        n = SysNarrowDecode(Source, Bytes, r)
        If n < Bytes Then
            s = StrAlloc(n * 2)
            MemCopy s, r, n * 2
            StrFree r
            r = s
        End If
    End If
    Widened = r
End Function

' The Bytes bytes at Other are still the ones the Units characters at Text give: nothing to take back, so characters that the
' encoding does not have stay what they are.
Private Function Unchanged(ByVal Text As LongLong, ByVal Units As LongLong, ByVal Other As LongLong, ByVal Bytes As LongLong) As Boolean
    Dim k As LongLong, u As Integer, b As LongLong
    Do While k < Units And k < Bytes
        u = MemInteger(Text + k * 2)
        If (u And &HFF80) <> 0 Then Exit Do
        If u <> MemByte(Other + k) Then Exit Function
        k = k + 1
    Loop
    If k = Units Or k = Bytes Then Unchanged = (Units = Bytes): Exit Function
    If NarrowBytes(Text, Units) <> Bytes Then Exit Function
    b = MemAlloc(Bytes)
    Narrow Text, Units, b, Bytes
    Unchanged = SameBytes(b, Other, Bytes)
    MemFree b
End Function

Private Function SameBytes(ByVal A As LongLong, ByVal B As LongLong, ByVal Bytes As LongLong) As Boolean
    Dim k As LongLong
    For k = 0 To Bytes - 1
        If MemByte(A + k) <> MemByte(B + k) Then Exit Function
    Next
    SameBytes = True
End Function

' The String variable at Slot gets the text of the Bytes bytes at Source (0: vbNullString).
Private Sub TextBack(ByVal Slot As LongLong, ByVal Source As LongLong, ByVal Bytes As LongLong)
    Dim old As LongLong, s As LongLong
    old = MemLongLong(Slot)
    If Source <> 0 Then
        If old <> 0 Then
            If Unchanged(old, StrLenB(old) \ 2, Source, Bytes) Then Exit Sub
        End If
        s = Widened(Source, Bytes)
    ElseIf old = 0 Then
        Exit Sub
    End If
    MemLongLong(Slot) = s
    StrFree old
End Sub

' The same for a text of Bytes bytes in UTF-16.
Private Sub WideBack(ByVal Slot As LongLong, ByVal Source As LongLong, ByVal Bytes As LongLong)
    Dim old As LongLong, s As LongLong
    old = MemLongLong(Slot)
    If Source <> 0 Then
        Bytes = Bytes And -2
        If old <> 0 Then
            If StrLenB(old) = Bytes Then If SameBytes(old, Source, Bytes) Then Exit Sub
        End If
        s = StrAlloc(Bytes)
        MemCopy s, Source, Bytes
    ElseIf old = 0 Then
        Exit Sub
    End If
    MemLongLong(Slot) = s
    StrFree old
End Sub

' The String * Units at Text as Units bytes at Dest: cut to them (never inside a character), or filled with spaces.
Private Sub NarrowFixed(ByVal Text As LongLong, ByVal Units As LongLong, ByVal Dest As LongLong)
    Dim n As LongLong, lo As LongLong, hi As LongLong, k As LongLong, bytes As LongLong
    k = Units
    bytes = NarrowBytes(Text, Units)
    If bytes > Units Then
        ' the most characters that fit
        hi = Units
        Do While lo < hi
            k = (lo + hi + 1) \ 2
            If NarrowBytes(Text, k) <= Units Then lo = k Else hi = k - 1
        Loop
        k = lo
        If k > 0 Then
            If (MemInteger(Text + (k - 1) * 2) And &HFC00&) = &HD800& Then k = k - 1
        End If
        bytes = NarrowBytes(Text, k)
    End If
    Narrow Text, k, Dest, bytes
    For n = bytes To Units - 1
        MemByte(Dest + n) = 32
    Next
End Sub

Private Sub FixedBack(ByVal Text As LongLong, ByVal Units As LongLong, ByVal Source As LongLong)
    Dim b As LongLong, s As LongLong, same As Boolean
    b = MemAlloc(Units)
    NarrowFixed Text, Units, b
    same = SameBytes(b, Source, Units)
    MemFree b
    If same Then Exit Sub
    s = Widened(Source, Units)
    StrFixSet Text, Units, s, 0
    StrFree s
End Sub

' ---------------------------------------------------------------- one value in its other form
' There is its place as the callee sees it, First a second copy of that as it was before the call: on Linux it tells which texts the
' callee has replaced; on Windows, where every text knows its length, it is There itself.

Private Sub Outward(ByVal Desc As LongLong, ByVal Here As LongLong, ByVal There As LongLong, ByVal First As LongLong)
    Dim s As LongLong, n As LongLong, b As LongLong, p As LongLong, i As LongLong, k As LongLong, d As LongLong
    Select Case MemLongLong(Desc + ND_KIND)
    Case 1
        MemCopy There, Here, MemLongLong(Desc + ND_WIDE)
    Case 2
        s = MemLongLong(Here)
        If s = 0 Then Exit Sub
        n = StrLenB(s) \ 2
        b = NarrowBytes(s, n)
        p = SysTextNew(b)
        If p = 0 Then RaiseNumber 14
        MemLongLong(There) = p
        MemLongLong(First) = p
        Narrow s, n, p, b
    Case 6
        s = MemLongLong(Here)
        If s = 0 Then Exit Sub
        b = StrLenB(s)
        p = SysTextNew(b)
        If p = 0 Then RaiseNumber 14
        MemLongLong(There) = p
        MemLongLong(First) = p
        MemCopy p, s, b
    Case 3
        NarrowFixed Here, MemLongLong(Desc + ND_EXTRA), There
    Case 4
        For i = 0 To MemLongLong(Desc + ND_COUNT) - 1
            p = Desc + ND_PARTS + i * NP_SIZE
            d = MemLongLong(p + NP_DESC)
            If d = 0 Then
                MemCopy There + MemLongLong(p + NP_THERE), Here + MemLongLong(p + NP_HERE), MemLongLong(p + NP_COUNT)
            Else
                For k = 0 To MemLongLong(p + NP_COUNT) - 1
                    b = MemLongLong(p + NP_THERE) + k * MemLongLong(d + ND_NARROW)
                    Outward d, Here + MemLongLong(p + NP_HERE) + k * MemLongLong(d + ND_WIDE), There + b, First + b
                Next
            End If
        Next
    Case 5
        ArrayOutward Desc, MemLongLong(Here), There
    End Select
End Sub

Private Sub Homeward(ByVal Desc As LongLong, ByVal Here As LongLong, ByVal There As LongLong, ByVal First As LongLong)
    Dim p As LongLong, i As LongLong, k As LongLong, d As LongLong, b As LongLong
    Select Case MemLongLong(Desc + ND_KIND)
    Case 1
        MemCopy Here, There, MemLongLong(Desc + ND_WIDE)
    Case 2
        p = MemLongLong(There)
        TextBack Here, p, SysTextBytes(p, MemLongLong(First), 0)
    Case 6
        p = MemLongLong(There)
        WideBack Here, p, SysTextBytes(p, MemLongLong(First), 1)
    Case 3
        FixedBack Here, MemLongLong(Desc + ND_EXTRA), There
    Case 4
        For i = 0 To MemLongLong(Desc + ND_COUNT) - 1
            p = Desc + ND_PARTS + i * NP_SIZE
            d = MemLongLong(p + NP_DESC)
            If d = 0 Then
                MemCopy Here + MemLongLong(p + NP_HERE), There + MemLongLong(p + NP_THERE), MemLongLong(p + NP_COUNT)
            Else
                For k = 0 To MemLongLong(p + NP_COUNT) - 1
                    b = MemLongLong(p + NP_THERE) + k * MemLongLong(d + ND_NARROW)
                    Homeward d, Here + MemLongLong(p + NP_HERE) + k * MemLongLong(d + ND_WIDE), There + b, First + b
                Next
            End If
        Next
    Case 5
        ArrayHomeward Desc, Here, There
    End Select
End Sub

' Frees the texts and arrays There holds.
Private Sub Discard(ByVal Desc As LongLong, ByVal There As LongLong, ByVal First As LongLong)
    Dim p As LongLong, i As LongLong, k As LongLong, d As LongLong, b As LongLong
    Select Case MemLongLong(Desc + ND_KIND)
    Case 2, 6
        SysTextFree MemLongLong(There), MemLongLong(First)
        MemLongLong(There) = 0
        MemLongLong(First) = 0
    Case 4
        For i = 0 To MemLongLong(Desc + ND_COUNT) - 1
            p = Desc + ND_PARTS + i * NP_SIZE
            d = MemLongLong(p + NP_DESC)
            If d <> 0 Then
                For k = 0 To MemLongLong(p + NP_COUNT) - 1
                    b = MemLongLong(p + NP_THERE) + k * MemLongLong(d + ND_NARROW)
                    Discard d, There + b, First + b
                Next
            End If
        Next
    Case 5
        p = MemLongLong(There)
        If p = 0 Then Exit Sub
        MemLongLong(There) = 0
        d = MemLongLong(Desc + ND_PARTS + NP_DESC)
        If MemLongLong(d + ND_KIND) <> 1 And SysSafeSize(p) = MemLongLong(d + ND_NARROW) Then
            b = SysSafeData(p)
            If b <> 0 Then
                For k = 0 To SysSafeTotal(p) - 1
                    Discard d, b + k * MemLongLong(d + ND_NARROW), b + k * MemLongLong(d + ND_NARROW)
                Next
            End If
        End If
        SysSafeFree p
    End Select
End Sub

' ---------------------------------------------------------------- whole arrays (Windows only: SAFEARRAYs)
' UBE's descriptor (Runtime, "Arrays"): +0 the dimensions, +16 its locks, +48 the data, from +56 per dimension the count and the lower bound.

' The array of descriptor D (0: none yet) as a new SAFEARRAY, whose address goes to There.
Private Sub ArrayOutward(ByVal Desc As LongLong, ByVal D As LongLong, ByVal There As LongLong)
    Dim e As LongLong, sa As LongLong, k As LongLong, n As LongLong, dims As LongLong, src As LongLong, dst As LongLong, cnt As LongLong, lo As LongLong
    If D = 0 Then Exit Sub
    e = MemLongLong(Desc + ND_PARTS + NP_DESC)
    dims = MemLongLong(D)
    For k = 0 To dims - 1
        ' (its bounds are Longs)
        cnt = MemLongLong(D + 56 + 16 * k)
        lo = MemLongLong(D + 64 + 16 * k)
        If cnt > 2147483647 Or lo < -2147483648^ Or lo > 2147483647 Then RaiseNumber 6
    Next
    sa = SysSafeNew(MemLongLong(Desc + ND_EXTRA), dims, MemLongLong(e + ND_NARROW))
    If sa = 0 Then RaiseNumber 7
    MemLongLong(There) = sa
    For k = 0 To dims - 1
        SysSafeSetBound sa, k, MemLongLong(D + 56 + 16 * k), MemLongLong(D + 64 + 16 * k)
    Next
    If Not SysSafeFill(sa, (MemLongLong(D + 8) And 1) <> 0) Then RaiseNumber 7
    n = ArrTotal(D)
    src = MemLongLong(D + 48)
    dst = SysSafeData(sa)
    If MemLongLong(e + ND_KIND) = 1 Then
        If n > 0 Then MemCopy dst, src, n * MemLongLong(e + ND_WIDE)
        Exit Sub
    End If
    For k = 0 To n - 1
        Outward e, src + k * MemLongLong(e + ND_WIDE), dst + k * MemLongLong(e + ND_NARROW), dst + k * MemLongLong(e + ND_NARROW)
    Next
End Sub

' The SAFEARRAY at There goes back into the array variable at Here, with the bounds the callee gave it.
Private Sub ArrayHomeward(ByVal Desc As LongLong, ByVal Here As LongLong, ByVal There As LongLong)
    Dim e As LongLong, sa As LongLong, d As LongLong, nd As LongLong, k As LongLong, dims As LongLong, same As Boolean
    Dim b As LongLong, src As LongLong, dst As LongLong, n As LongLong, cnt As LongLong, lo As LongLong
    sa = MemLongLong(There)
    d = MemLongLong(Here)
    e = MemLongLong(Desc + ND_PARTS + NP_DESC)
    If sa = 0 And d = 0 Then Exit Sub
    If sa <> 0 Then
        dims = SysSafeDims(sa)
        If SysSafeSize(sa) <> MemLongLong(e + ND_NARROW) Then RaiseNumber 13
        If d <> 0 Then same = (MemLongLong(d) = dims)
        If same Then
            For k = 0 To dims - 1
                SysSafeBound sa, k, cnt, lo
                If cnt <> MemLongLong(d + 56 + 16 * k) Or lo <> MemLongLong(d + 64 + 16 * k) Then same = False
            Next
        End If
    End If
    If Not same Then
        If d <> 0 Then
            If MemLongLong(d + 16) <> 0 Or (MemLongLong(d + 8) And 1) <> 0 Then RaiseNumber 10
        End If
        If sa <> 0 Then
            b = MemAlloc(dims * 16)
            For k = 0 To dims - 1
                SysSafeBound sa, k, cnt, lo
                MemLongLong(b + 16 * k) = lo
                MemLongLong(b + 16 * k + 8) = lo + cnt - 1
            Next
            nd = ArrNew(dims, MemLongLong(e + ND_WIDE), MemLongLong(Desc + ND_PARTS + NP_HERE), MemLongLong(Desc + ND_PARTS + NP_INFO), 0, b)
            MemFree b
        End If
        MemLongLong(Here) = nd
        ArrFree d
        d = nd
        If d = 0 Then Exit Sub
    End If
    n = ArrTotal(d)
    src = SysSafeData(sa)
    dst = MemLongLong(d + 48)
    If src = 0 Then Exit Sub
    If MemLongLong(e + ND_KIND) = 1 Then
        If n > 0 Then MemCopy dst, src, n * MemLongLong(e + ND_WIDE)
        Exit Sub
    End If
    For k = 0 To n - 1
        Homeward e, dst + k * MemLongLong(e + ND_WIDE), src + k * MemLongLong(e + ND_NARROW), src + k * MemLongLong(e + ND_NARROW)
    Next
End Sub

' ---------------------------------------------------------------- a call

' A ByVal String: the address of its text for the callee. Text is a String (Units -1), or the address of Units characters. After
' the call the text goes back to the String at Back, or with Fixed to the String * Fixed there (0: nowhere).
Public Function DeclText(Frame As LongLong, ByVal Text As LongLong, ByVal Units As LongLong, ByVal Back As LongLong, _
    ByVal Fixed As LongLong, ByVal Wide As Long) As LongLong
    Dim n As LongLong, node As LongLong
    If Units < 0 Then
        If Text = 0 Then Exit Function
        Units = StrLenB(Text) \ 2
    End If
    If Wide <> 0 Then n = Units * 2 Else n = NarrowBytes(Text, Units)
    node = SysAlloc(DN_DATA + n + 2)
    If node = 0 Then RaiseNumber 14
    MemLongLong(node + DN_NEXT) = Frame
    MemLongLong(node + DN_BACK) = Back
    MemLongLong(node + DN_FIX) = Fixed
    MemLongLong(node + DN_BYTES) = n
    MemLong(node + DN_WIDE) = Wide
    If n <= 2147483647 Then MemLong(node + DN_DATA - 4) = n
    Frame = node
    If Wide <> 0 Then MemCopy node + DN_DATA, Text, n Else Narrow Text, Units, node + DN_DATA, n
    DeclText = node + DN_DATA
End Function

' The value at Here (a String variable, a Type, an array variable) in its other form: the address of that. Back: it goes back after the call.
Public Function DeclPlace(Frame As LongLong, ByVal Here As LongLong, ByVal Desc As LongLong, ByVal Back As Long) As LongLong
    Dim node As LongLong, n As LongLong, first As LongLong
    n = MemLongLong(Desc + ND_NARROW)
    node = SysAlloc(DN_DATA + n + SysTextTwice() * n)
    If node = 0 Then RaiseNumber 7
    MemLongLong(node + DN_NEXT) = Frame
    If Back <> 0 Then MemLongLong(node + DN_BACK) = Here
    MemLongLong(node + DN_DESC) = Desc
    Frame = node
    DeclPlace = node + DN_DATA
    first = DeclPlace + SysTextTwice() * n
    Outward Desc, Here, DeclPlace, first
End Function

' After the call: everything back into the variables, in the order of the parameters.
Public Sub DeclBack(Frame As LongLong)
    Dim node As LongLong, prev As LongLong, nxt As LongLong, back As LongLong, desc As LongLong, there As LongLong, s As LongLong
    node = Frame
    Do While node <> 0
        nxt = MemLongLong(node + DN_NEXT)
        MemLongLong(node + DN_NEXT) = prev
        prev = node
        node = nxt
    Loop
    Frame = prev
    node = Frame
    Do While node <> 0
        back = MemLongLong(node + DN_BACK)
        desc = MemLongLong(node + DN_DESC)
        there = node + DN_DATA
        If back = 0 Then
        ElseIf desc <> 0 Then
            Homeward desc, back, there, there + SysTextTwice() * MemLongLong(desc + ND_NARROW)
        ElseIf MemLong(node + DN_WIDE) <> 0 Then
            If MemLongLong(node + DN_FIX) = 0 Then
                WideBack back, there, MemLongLong(node + DN_BYTES)
            Else
                MemCopy back, there, MemLongLong(node + DN_BYTES)
            End If
        ElseIf MemLongLong(node + DN_FIX) = 0 Then
            TextBack back, there, MemLongLong(node + DN_BYTES)
        ElseIf Not Unchanged(back, MemLongLong(node + DN_FIX), there, MemLongLong(node + DN_BYTES)) Then
            s = Widened(there, MemLongLong(node + DN_BYTES))
            StrFixSet back, MemLongLong(node + DN_FIX), s, 0
            StrFree s
        End If
        node = MemLongLong(node + DN_NEXT)
    Loop
    node = Frame
    Frame = 0
    DeclFree node
End Sub

Public Sub DeclFree(ByVal Node As LongLong)
    Dim nxt As LongLong, desc As LongLong
    Do While Node <> 0
        nxt = MemLongLong(Node + DN_NEXT)
        desc = MemLongLong(Node + DN_DESC)
        If desc <> 0 Then Discard desc, Node + DN_DATA, Node + DN_DATA + SysTextTwice() * MemLongLong(desc + ND_NARROW)
        SysFree Node
        Node = nxt
    Loop
End Sub

' The String a Declare gives.
Public Function DeclResult(ByVal Text As LongLong, ByVal Wide As Long) As String
    Dim s As LongLong
    If Text = 0 Then Exit Function
    If Wide <> 0 Then
        WideBack VarPtr(s), Text, SysTextBytes(Text, 0, 1)
    Else
        s = Widened(Text, SysTextBytes(Text, 0, 0))
    End If
    SysResultFree Text
    DeclResult = StrTake(s)
End Function
