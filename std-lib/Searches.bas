Attribute VB_Name = "Searches"
' Finding text in text: InStr, InStrRev, Replace, Split, Filter and Like, by units or without case (vb6-lang/10-strings.md "Text
' search normalisation"). Without case, a table T gives for each unit what it counts as: its lower case, or two letters (ß: ss) in
' the locales that write it so. T = 0: the units themselves. The functions that end in Binary are the ones of Strings.bas without
' their Compare argument: the compiler calls them when it is left out or 0, so that a program without text comparison does not
' contain the tables for it.
Option Explicit

' The letters that count as two, in Letters
Private Const L_AE As Long = 1
Private Const L_OE As Long = 2
Private Const L_TH As Long = 4
Private Const L_SS As Long = 8
Private Const L_SZ As Long = 16
Private Const L_WIDTH As Long = 32         ' full width and half width are the same
Private Const L_KANA As Long = 64          ' Hiragana and Katakana too

Private Tables(0 To 127) As LongLong       ' by those bits: 65536 Longs, the first unit and the second * 65536

' The parts of a Like pattern: each matches one character, except LK_STAR (any run, also none).
Private Const LK_CHAR As Long = 1      ' the unit in ta
Private Const LK_ANY As Long = 2       ' ?
Private Const LK_DIGIT As Long = 3     ' #: 0 to 9, or the full-width digits
Private Const LK_SET As Long = 4       ' [list]: the ranges ta to ta + tn - 1
Private Const LK_NOTSET As Long = 5    ' [!list]
Private Const LK_STAR As Long = 6      ' *

' ---------------------------------------------------------------- what units count as

' The table for a Compare argument that is not 0. All: Replace, Split and InStrRev know the ligatures of two locales more.
Public Function SearchTable(ByVal Compare As Long, ByVal All As Boolean) As LongLong
    Dim lcid As Long, order As Long, bits As Long, t As LongLong, old As LongLong
    CompareLcid Compare, lcid, order
    Select Case lcid
    Case &H407, &H409, &H40A, &H40B, &H40C, &H410, &H413, &H416, &H41D, &H807, &H809, &H80A, &H80C, &H810, &H813, &H816, &HC09, &HC0A, _
        &HC0C, &H1009, &H100C, &H1409
        bits = L_AE Or L_OE Or L_TH Or L_SS
    Case &H1007, &H1407
        If All Then bits = L_AE Or L_OE Or L_TH Or L_SS
    Case &HC07: bits = L_AE Or L_OE Or L_TH Or L_SZ
    Case &H405, &H40E, &H415, &H41B: bits = L_SS
    Case &H406, &H40F, &H414: bits = L_OE Or L_SS
    Case &H41F: bits = L_AE Or L_OE Or L_SS
    End Select
    ' the user's language, whatever the argument says
    Select Case SysTextLcid() And 1023
    Case &H4, &H12: bits = bits Or L_WIDTH
    Case &H11: bits = bits Or L_WIDTH Or L_KANA
    End Select
    t = AtomicAdd(Tables(bits), 0)
    If t = 0 Then
        t = MadeTable(bits)
        old = AtomicCompareExchange(Tables(bits), t, 0)
        If old <> 0 Then
            MemFree t
            t = old
        End If
    End If
    SearchTable = t
End Function

Private Function MadeTable(ByVal Bits As Long) As LongLong
    Dim t As LongLong, low As LongLong, k As Long
    low = CaseTable(False)
    t = MemAlloc(262144)
    For k = 0 To 65535
        MemLong(t + k * 4) = MemInteger(low + k * 2) And &HFFFF&
    Next
    If (Bits And L_AE) <> 0 Then Pair t, &HC6, 97, 101: Pair t, &HE6, 97, 101
    If (Bits And L_OE) <> 0 Then Pair t, &H152, 111, 101: Pair t, &H153, 111, 101
    If (Bits And L_TH) <> 0 Then Pair t, &HDE, 116, 104: Pair t, &HFE, 116, 104
    If (Bits And L_SS) <> 0 Then Pair t, &HDF, 115, 115
    If (Bits And L_SZ) <> 0 Then Pair t, &HDF, 115, 122
    If (Bits And L_WIDTH) <> 0 Then Widths t, (Bits And L_KANA) <> 0
    MadeTable = t
End Function

Private Sub Pair(ByVal T As LongLong, ByVal Unit As Long, ByVal First As Long, ByVal Second As Long)
    MemLong(T + Unit * 4) = Second * 65536 + First
End Sub

' Full and half width: letters as half ones, Katakana as full ones with the voice marks apart; Hiragana as Katakana.
Private Sub Widths(ByVal T As LongLong, ByVal Kana As Boolean)
    Dim k As Long, u As Long, s As String
    For k = 0 To 93
        MemLong(T + (&HFF01& + k) * 4) = MemLong(T + (33 + k) * 4)
    Next
    MemLong(T + &H3000& * 4) = 32
    s = "¢£¬¯¦¥₩"
    For k = 0 To 6
        MemLong(T + (&HFFE0& + k) * 4) = UnitAt(StrPtr(s), k)
    Next
    s = "。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン゛゜"
    For k = 0 To 62
        MemLong(T + (&HFF61& + k) * 4) = UnitAt(StrPtr(s), k)
    Next
    ' the half-width Korean letters
    MemLong(T + &HFFA0& * 4) = &H3164&
    For k = 0 To 29: MemLong(T + (&HFFA1& + k) * 4) = &H3131& + k: Next
    For k = 0 To 5
        MemLong(T + (&HFFC2& + k) * 4) = &H314F& + k
        MemLong(T + (&HFFCA& + k) * 4) = &H3155& + k
        MemLong(T + (&HFFD2& + k) * 4) = &H315B& + k
    Next
    For k = 0 To 2: MemLong(T + (&HFFDA& + k) * 4) = &H3161& + k: Next
    ' the voiced ones: the letter before them and the mark
    For u = &H30AC& To &H30C2& Step 2: Pair T, u, u - 1, &H309B&: Next
    For u = &H30C5& To &H30C9& Step 2: Pair T, u, u - 1, &H309B&: Next
    For u = &H30D0& To &H30DC& Step 3
        Pair T, u, u - 1, &H309B&
        Pair T, u + 1, u - 1, &H309C&
    Next
    Pair T, &H30F4&, &H30A6&, &H309B&
    Pair T, &H30F7&, &H30EF&, &H309B&
    Pair T, &H30FA&, &H30F2&, &H309B&
    If Kana Then
        For u = &H3041& To &H3096&
            MemLong(T + u * 4) = MemLong(T + (u + 96) * 4)
        Next
        MemLong(T + &H309D& * 4) = &H30FD&
        MemLong(T + &H309E& * 4) = &H30FE&
    End If
End Sub

Private Function UnitAt(ByVal S As LongLong, ByVal K As LongLong) As Long
    UnitAt = MemInteger(S + K * 2) And &HFFFF&
End Function

' The units that the N ones of S count as, a new String.
Private Function Counted(ByVal T As LongLong, ByVal S As LongLong, ByVal N As LongLong) As LongLong
    Dim k As LongLong, o As LongLong, x As Long
    For k = 0 To N - 1
        o = o + 2
        If (MemLong(T + UnitAt(S, k) * 4) And &HFFFF0000) <> 0 Then o = o + 2
    Next
    Counted = StrAlloc(o)
    o = Counted
    For k = 0 To N - 1
        x = MemLong(T + UnitAt(S, k) * 4)
        MemInteger(o) = Low16(x)
        o = o + 2
        If (x And &HFFFF0000) <> 0 Then MemInteger(o) = High16(x): o = o + 2
    Next
End Function

Private Function Low16(ByVal X As Long) As Integer
    X = X And &HFFFF&
    If X > 32767 Then Low16 = X - 65536 Else Low16 = X
End Function

Private Function High16(ByVal X As Long) As Integer
    High16 = (X And &HFFFF0000) \ 65536
End Function

' ---------------------------------------------------------------- finding

' The first place K (0-based, From or later) in the N units of S where F's M units are, or -1; After: the place behind them. With a
' table T, F is what Counted made; then a place can lie within a letter that counts as two, unless Whole.
Private Function FindIn(ByVal T As LongLong, ByVal S As LongLong, ByVal N As LongLong, ByVal F As LongLong, ByVal M As LongLong, _
    ByVal From As LongLong, ByVal Whole As Boolean, ByRef After As LongLong) As LongLong
    Dim k As LongLong, j As LongLong, first As Integer, x As Long, u As Long
    FindIn = -1
    If M = 0 Then FindIn = From: After = From: Exit Function
    first = MemInteger(F)
    If T = 0 Then
        For k = From To N - M
            If MemInteger(S + k * 2) = first Then
                For j = 1 To M - 1
                    If MemInteger(S + (k + j) * 2) <> MemInteger(F + j * 2) Then Exit For
                Next
                If j >= M Then FindIn = k: After = k + M: Exit Function
            End If
        Next
        Exit Function
    End If
    u = first And &HFFFF&
    For k = From To N - 1
        x = MemLong(T + UnitAt(S, k) * 4)
        If (x And &HFFFF&) = u Then
            If StartsAt(T, S, N, F, M, k, False, Whole, After) Then FindIn = k: Exit Function
        End If
        If (x And &HFFFF0000) <> 0 And Not Whole Then
            If High16(x) = first Then
                If StartsAt(T, S, N, F, M, k, True, False, After) Then FindIn = k: Exit Function
            End If
        End If
    Next
End Function

' F's units are at place K of S (at its second half when Half).
Private Function StartsAt(ByVal T As LongLong, ByVal S As LongLong, ByVal N As LongLong, ByVal F As LongLong, ByVal M As LongLong, _
    ByVal K As LongLong, ByVal Half As Boolean, ByVal Whole As Boolean, ByRef After As LongLong) As Boolean
    Dim j As LongLong, x As Long
    Do While j < M
        If K >= N Then Exit Function
        x = MemLong(T + UnitAt(S, K) * 4)
        If Not Half Then
            If (x And &HFFFF&) <> UnitAt(F, j) Then Exit Function
            j = j + 1
        End If
        If (x And &HFFFF0000) <> 0 Then
            If j < M Then
                If High16(x) <> MemInteger(F + j * 2) Then Exit Function
                j = j + 1
            ElseIf Whole Then
                Exit Function
            End If
        End If
        Half = False
        K = K + 1
    Loop
    After = K
    StartsAt = True
End Function

' The text to look for, as FindIn wants it: Made is what has to be freed.
Private Function Wanted(ByVal T As LongLong, ByVal F As LongLong, ByRef Made As LongLong) As LongLong
    Wanted = F
    If T <> 0 And F <> 0 Then Made = Counted(T, F, StrLenB(F) \ 2): Wanted = Made
End Function

' Count units of the string at S from unit First, as a new String.
Private Function Piece(ByVal S As LongLong, ByVal First As LongLong, ByVal Count As LongLong) As String
    Dim r As LongLong
    r = StrAlloc(Count * 2)
    If Count > 0 Then MemCopy r, S + First * 2, Count * 2
    Piece = StrTake(r)
End Function

' ---------------------------------------------------------------- InStr

' In order (as VB6): String1 empty: 0; String2 empty: Start (unchecked); Start < 1: error 5; Start past the end: 0.
Public Function PlaceOf(ByVal Start As LongLong, ByVal S As LongLong, ByVal F As LongLong, ByVal Compare As Long) As LongLong
    Dim t As LongLong
    If StrLenB(S) < 2 Then Exit Function
    If StrLenB(F) < 2 Then PlaceOf = Start: Exit Function
    If Start < 1 Then RaiseNumber 5
    If Compare <> 0 Then t = SearchTable(Compare, False)
    PlaceOf = PlaceBy(t, Start, S, F)
End Function

Private Function PlaceBy(ByVal T As LongLong, ByVal Start As LongLong, ByVal S As LongLong, ByVal F As LongLong) As LongLong
    Dim n As LongLong, made As LongLong, after As LongLong
    n = StrLenB(S) \ 2
    If Start > n Then Exit Function
    F = Wanted(T, F, made)
    PlaceBy = FindIn(T, S, n, F, StrLenB(F) \ 2, Start - 1, False, after) + 1
    StrFree made
End Function

Public Function InStrBinary(ByVal Start As LongLong, String1 As String, String2 As String, Optional ByVal Compare As Long) As LongLong
Attribute InStrBinary.UBE_NamedArgs = False
    If StrLenB(StrPtr(String1)) < 2 Then Exit Function
    If StrLenB(StrPtr(String2)) < 2 Then InStrBinary = Start: Exit Function
    If Start < 1 Then RaiseNumber 5
    InStrBinary = PlaceBy(0, Start, StrPtr(String1), StrPtr(String2))
End Function

' InStr with two arguments in a module with Option Compare Text.
Public Function InStrText2(String1 As String, String2 As String) As LongLong
    InStrText2 = PlaceOf(1, StrPtr(String1), StrPtr(String2), 1)
End Function

' The last place within the first Start characters (-1: all of them).
Public Function LastPlace(ByVal T As LongLong, ByVal S As LongLong, ByVal F As LongLong, ByVal Start As LongLong) As LongLong
    Dim n As LongLong, m As LongLong, made As LongLong, k As LongLong, after As LongLong, first As Integer, x As Long
    If Start = 0 Or Start < -1 Then RaiseNumber 5
    n = StrLenB(S) \ 2
    If Start = -1 Then Start = n
    If Start > n Then Exit Function
    If StrLenB(F) < 2 Then LastPlace = Start: Exit Function
    F = Wanted(T, F, made)
    m = StrLenB(F) \ 2
    first = MemInteger(F)
    If T = 0 Then
        For k = Start - m To 0 Step -1
            If MemInteger(S + k * 2) = first Then
                If FindIn(0, S, k + m, F, m, k, False, after) >= 0 Then LastPlace = k + 1: Exit For
            End If
        Next
    Else
        For k = Start - 1 To 0 Step -1
            x = MemLong(T + UnitAt(S, k) * 4)
            If (x And &HFFFF0000) <> 0 And High16(x) = first Then
                If StartsAt(T, S, Start, F, m, k, True, False, after) Then LastPlace = k + 1: Exit For
            End If
            If Low16(x) = first Then
                If StartsAt(T, S, Start, F, m, k, False, False, after) Then LastPlace = k + 1: Exit For
            End If
        Next
    End If
    StrFree made
End Function

Public Function InStrRevBinary(StringCheck As String, StringMatch As String, Optional ByVal Start As LongLong = -1, _
    Optional ByVal Compare As Long) As LongLong
    InStrRevBinary = LastPlace(0, StrPtr(StringCheck), StrPtr(StringMatch), Start)
End Function

' ---------------------------------------------------------------- Replace

Public Function Replaced(ByVal T As LongLong, ByVal S As LongLong, ByVal F As LongLong, ByVal W As LongLong, ByVal Start As LongLong, _
    ByVal Count As LongLong) As String
    Dim n As LongLong, m As LongLong, nw As LongLong, k As LongLong, hits As LongLong, r As LongLong, o As LongLong, p As LongLong
    Dim made As LongLong, after As LongLong, cut As LongLong
    If Count < -1 Then RaiseNumber 5
    If Start <= 0 Then RaiseNumber 5
    n = StrLenB(S) \ 2
    nw = StrLenB(W) \ 2
    If Start > n + 1 Then Exit Function
    If StrLenB(F) < 2 Or Count = 0 Or Start > n Then Replaced = Piece(S, Start - 1, n - Start + 1): Exit Function
    F = Wanted(T, F, made)
    m = StrLenB(F) \ 2
    ' count the replacements and the units they take away, then build the result in one piece
    k = FindIn(T, S, n, F, m, Start - 1, True, after)
    Do While k >= 0
        hits = hits + 1
        cut = cut + after - k
        If hits = Count Then Exit Do
        k = FindIn(T, S, n, F, m, after, True, after)
    Loop
    r = StrAlloc((n - Start + 1 - cut + hits * nw) * 2)
    p = Start - 1
    Do While hits > 0
        k = FindIn(T, S, n, F, m, p, True, after)
        If k > p Then MemCopy r + o * 2, S + p * 2, (k - p) * 2
        o = o + k - p
        If nw > 0 Then MemCopy r + o * 2, W, nw * 2
        o = o + nw
        p = after
        hits = hits - 1
    Loop
    If n > p Then MemCopy r + o * 2, S + p * 2, (n - p) * 2
    StrFree made
    Replaced = StrTake(r)
End Function

Public Function ReplaceBinary(Expression As String, Find As String, ReplaceWith As String, _
    Optional ByVal Start As LongLong = 1, Optional ByVal Count As LongLong = -1, Optional ByVal Compare As Long) As String
Attribute ReplaceBinary.UBE_ArgNames = "Expression Find Replace Start Count Compare"
    ReplaceBinary = Replaced(0, StrPtr(Expression), StrPtr(Find), StrPtr(ReplaceWith), Start, Count)
End Function

' ---------------------------------------------------------------- Split

' (An empty delimiter gives the whole expression, whatever the other arguments say.)
Public Function Pieces(ByVal T As LongLong, ByVal S As LongLong, ByVal F As LongLong, ByVal Limit As LongLong) As String()
    Dim n As LongLong, m As LongLong, k As LongLong, p As LongLong, cnt As LongLong, i As LongLong, r() As String
    Dim made As LongLong, after As LongLong
    n = StrLenB(S) \ 2
    If StrLenB(F) < 2 Then
        ReDim r(0 To 0)
        r(0) = Piece(S, 0, n)
        Pieces = r
        Exit Function
    End If
    If Limit < -1 Then RaiseNumber 5
    If n = 0 Or Limit = 0 Then
        ReDim r(0 To -1)
        Pieces = r
        Exit Function
    End If
    F = Wanted(T, F, made)
    m = StrLenB(F) \ 2
    ' the number of pieces first
    cnt = 1
    k = FindIn(T, S, n, F, m, 0, True, after)
    Do While k >= 0
        If cnt = Limit Then Exit Do
        cnt = cnt + 1
        k = FindIn(T, S, n, F, m, after, True, after)
    Loop
    ReDim r(0 To cnt - 1)
    For i = 0 To cnt - 2
        k = FindIn(T, S, n, F, m, p, True, after)
        r(i) = Piece(S, p, k - p)
        p = after
    Next
    r(cnt - 1) = Piece(S, p, n - p)
    StrFree made
    Pieces = r
End Function

Public Function SplitBinary(Expression As String, Optional Delimiter As String = " ", Optional ByVal Limit As LongLong = -1, _
    Optional ByVal Compare As Long) As String()
    SplitBinary = Pieces(0, StrPtr(Expression), StrPtr(Delimiter), Limit)
End Function

' ---------------------------------------------------------------- Filter

' The Strings of the array D (its descriptor; 0: a result without an array) with F in them, or those without it. An empty F is in all of them.
Public Function Filtered(ByVal D As LongLong, ByVal F As LongLong, ByVal Include As Boolean, ByVal T As LongLong) As String()
    Dim n As LongLong, p As LongLong, i As LongLong, cnt As LongLong, r() As String, keep() As Boolean
    If D = 0 Then ReDim r(0 To -1): Filtered = r: Exit Function
    If MemLongLong(D) <> 1 Then RaiseNumber 13
    n = MemLongLong(D + 56)
    p = MemLongLong(D + 48)
    If n > 0 Then ReDim keep(0 To n - 1)
    For i = 0 To n - 1
        If StrLenB(F) < 2 Then
            keep(i) = Include
        Else
            keep(i) = (PlaceBy(T, 1, MemLongLong(p + i * 8), F) > 0) = Include
        End If
        If keep(i) Then cnt = cnt + 1
    Next
    ReDim r(0 To cnt - 1)
    cnt = 0
    For i = 0 To n - 1
        If keep(i) Then r(cnt) = Piece(MemLongLong(p + i * 8), 0, StrLenB(MemLongLong(p + i * 8)) \ 2): cnt = cnt + 1
    Next
    Filtered = r
End Function

Public Function FilterBinary(SourceArray() As String, Match As String, Optional ByVal Include As Boolean = True, _
    Optional ByVal Compare As Long) As String()
    FilterBinary = Filtered(MemLongLong(VarPtr(SourceArray)), StrPtr(Match), Include, 0)
End Function

' ---------------------------------------------------------------- StrComp

Public Function StrCompBinary(String1 As String, String2 As String, Optional ByVal Compare As Long) As Integer
    StrCompBinary = StrCompare(StrPtr(String1), StrPtr(String2))
End Function

' ---------------------------------------------------------------- Like

Public Function StrLike(ByVal S As LongLong, ByVal Pattern As LongLong) As Boolean
    StrLike = Alike(0, S, Pattern)
End Function

' Like in a module with Option Compare Text.
Public Function TextLike(ByVal S As LongLong, ByVal Pattern As LongLong) As Boolean
    TextLike = Alike(SearchTable(1, False), S, Pattern)
End Function

' What unit I counts as: X, and the second half in Second (-1: none).
Private Function Seen(ByVal T As LongLong, ByVal S As LongLong, ByVal I As LongLong, ByRef Second As Long) As Long
    Dim x As Long
    Second = -1
    Seen = UnitAt(S, I)
    If T = 0 Then Exit Function
    x = MemLong(T + Seen * 4)
    Seen = x And &HFFFF&
    If (x And &HFFFF0000) <> 0 Then Second = High16(x) And &HFFFF&
End Function

' S Like Pattern. The whole pattern is read first, so a bad one (a missing ], a range whose start is above its end) always gives
' error 93. Matching goes back over the last * only, so its time is at most the length of S times the length of Pattern.
' A letter that counts as two is one character for ? and [!list], and two units for everything else.
Private Function Alike(ByVal T As LongLong, ByVal S As LongLong, ByVal Pattern As LongLong) As Boolean
    Dim pn As LongLong, sn As LongLong, i As LongLong, nt As LongLong, nr As LongLong, lo As Long, hi As Long, lo2 As Long, hi2 As Long
    Dim neg As Boolean, tk() As Long, ta() As Long, tn() As Long, rlo() As Long, rhi() As Long, rtwo() As Boolean
    pn = StrLenB(Pattern) \ 2
    sn = StrLenB(S) \ 2
    ReDim tk(0 To 2 * pn): ReDim ta(0 To 2 * pn): ReDim tn(0 To 2 * pn)
    ReDim rlo(0 To pn): ReDim rhi(0 To pn): ReDim rtwo(0 To pn)
    Do While i < pn
        Select Case LikeSpecial(Pattern, i, pn)
        Case 42 ' *
            If nt = 0 Then
                tk(nt) = LK_STAR: nt = nt + 1
            ElseIf tk(nt - 1) <> LK_STAR Then
                tk(nt) = LK_STAR: nt = nt + 1
            End If
            i = i + 1
        Case 63 ' ?
            tk(nt) = LK_ANY: nt = nt + 1: i = i + 1
        Case 35 ' #
            tk(nt) = LK_DIGIT: nt = nt + 1: i = i + 1
        Case 91 ' [
            i = i + 1
            neg = False
            If LikeSpecial(Pattern, i, pn) = 33 Then neg = True: i = i + 1
            If i >= pn Then RaiseNumber 93: Exit Function
            If LikeSpecial(Pattern, i, pn) = 93 Then
                ' [] matches nothing (no part); [!] matches "!"
                If neg Then tk(nt) = LK_CHAR: ta(nt) = Seen(T, Pattern, i - 1, lo2): nt = nt + 1
                i = i + 1
            Else
                If neg Then tk(nt) = LK_NOTSET Else tk(nt) = LK_SET
                ta(nt) = nr
                Do
                    If i >= pn Then RaiseNumber 93: Exit Function
                    If LikeSpecial(Pattern, i, pn) = 93 Then i = i + 1: Exit Do
                    lo = Seen(T, Pattern, i, lo2)
                    hi = lo
                    i = i + 1
                    ' a - before ] (or first) is the character itself
                    If i + 1 < pn Then
                        If LikeSpecial(Pattern, i, pn) = 45 And LikeSpecial(Pattern, i + 1, pn) <> 93 Then
                            hi = Seen(T, Pattern, i + 1, hi2)
                            lo2 = -1
                            i = i + 2
                            If lo > hi Then RaiseNumber 93: Exit Function
                        End If
                    End If
                    rtwo(nr) = lo2 >= 0
                    If lo2 >= 0 Then hi = lo2
                    rlo(nr) = lo: rhi(nr) = hi: nr = nr + 1
                Loop
                tn(nt) = nr - ta(nt)
                nt = nt + 1
            End If
        Case Else
            tk(nt) = LK_CHAR: ta(nt) = Seen(T, Pattern, i, lo2): nt = nt + 1
            If lo2 >= 0 Then tk(nt) = LK_CHAR: ta(nt) = lo2: nt = nt + 1
            i = i + 1
        End Select
    Loop
    ' match: the place in S is si, with half after the first unit of a letter that counts as two; a failure after a * makes that *
    ' take one more
    Dim si As LongLong, ti As LongLong, starT As LongLong, starS As LongLong, c As Long, two As Long, ok As Boolean, j As LongLong
    Dim half As Boolean, starHalf As Boolean, more As Long, next2 As Long
    starT = -1
    Do While si < sn
        ok = False
        c = Seen(T, S, si, two)
        If half Then c = two: two = -1
        more = 1
        If ti < nt Then
            Select Case tk(ti)
            Case LK_STAR
                starT = ti: starS = si: starHalf = half: ti = ti + 1
                GoTo NextStep
            Case LK_CHAR: ok = (c = ta(ti))
            Case LK_ANY
                ok = True
                If two >= 0 Then more = 2
            Case LK_DIGIT: ok = (c >= 48 And c <= 57) Or (c >= &HFF10& And c <= &HFF19&)
            Case Else
                For j = ta(ti) To ta(ti) + tn(ti) - 1
                    If rtwo(j) Then
                        If c = rlo(j) Then
                            next2 = two
                            If next2 < 0 And si + 1 < sn Then next2 = Seen(T, S, si + 1, lo2)
                            If next2 = rhi(j) Then ok = True: more = 2: Exit For
                        End If
                    ElseIf c >= rlo(j) And c <= rhi(j) Then
                        ok = True: Exit For
                    End If
                Next
                If tk(ti) = LK_NOTSET Then
                    ok = Not ok
                    If two >= 0 Then more = 2 Else more = 1
                End If
            End Select
        End If
        If ok Then
            ti = ti + 1
        ElseIf starT >= 0 Then
            si = starS: half = starHalf: ti = starT + 1
            Seen T, S, si, two
            If half Then two = -1
            more = 1
        Else
            Exit Function
        End If
        ' on by more units
        Do While more > 0
            If two >= 0 Then
                half = True: two = -1
            Else
                half = False
                si = si + 1
                If more > 1 And si < sn Then Seen T, S, si, two
            End If
            more = more - 1
        Loop
        If Not ok Then starS = si: starHalf = half
NextStep:
    Loop
    ' the string is used up: only * may be left
    Do While ti < nt
        If tk(ti) <> LK_STAR Then Exit Function
        ti = ti + 1
    Loop
    Alike = True
End Function

' The special character of Like at unit I of the pattern (its code: * ? # [ ] ! -), also in its full-width
' form, else 0.
Private Function LikeSpecial(ByVal Pattern As LongLong, ByVal I As LongLong, ByVal N As LongLong) As Long
    Dim c As Long
    If I >= N Then Exit Function
    c = MemInteger(Pattern + I * 2) And &HFFFF&
    If c >= &HFF01& And c <= &HFF5E& Then c = c - &HFEE0&
    Select Case c
    Case 42, 63, 35, 91, 93, 33, 45: LikeSpecial = c
    End Select
End Function
