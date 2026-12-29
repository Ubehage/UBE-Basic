Attribute VB_Name = "TextForms"
' What Strings.StrConv does (vb6-lang/10-strings.md "StrConv"): case, width and kana of a text, directly in its characters, and its
' bytes in a code page. The same on every system and for every language.
Option Explicit

' The half-width kana U+FF61 to U+FF9F, as full-width ones.
Private Const WIDE_KANA As String = "。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン゛゜"
' The signs with another width: narrow and wide in turn. (A \ keeps its width, as in Windows.)
Private Const SIGNS As String = "¢￠£￡¥￥¦￤¬￢¯￣₩￦"

Private Function UnitAt(ByVal S As LongLong, ByVal K As LongLong) As Long
    UnitAt = MemInteger(S + K * 2) And &HFFFF&
End Function

Private Sub PutUnit(ByVal S As LongLong, ByVal K As LongLong, ByVal Unit As Long)
    If Unit > 32767 Then MemInteger(S + K * 2) = Unit - 65536 Else MemInteger(S + K * 2) = Unit
End Sub

' ---------------------------------------------------------------- the whole

' The text (or, for vbUnicode, the bytes) of Text changed as Conversion says. ByPage: LocaleID was given.
Private Function Changed(Text As String, ByVal Conversion As Long) As String
    Const CASES As Long = 3, WIDE As Long = 4, NARROW As Long = 8, KATAKANA As Long = 16, HIRAGANA As Long = 32
    If (Conversion And WIDE) <> 0 And (Conversion And NARROW) <> 0 Then RaiseNumber 5
    If (Conversion And KATAKANA) <> 0 And (Conversion And HIRAGANA) <> 0 Then RaiseNumber 5
    Changed = Text
    Select Case Conversion And CASES
    Case 1: Changed = MapCase(Changed, True)
    Case 2: Changed = MapCase(Changed, False)
    Case 3: Changed = ProperCase(Changed)
    End Select
    If (Conversion And WIDE) <> 0 Then Changed = Widened(Changed)
    If (Conversion And KATAKANA) <> 0 Then Changed = KanaMoved(Changed, &H3041, 96)
    If (Conversion And HIRAGANA) <> 0 Then Changed = KanaMoved(Changed, &H30A1, -96)
    If (Conversion And NARROW) <> 0 Then Changed = Narrowed(Changed)
End Function

' Conversion is 64 (vbUnicode) or 128 (vbFromUnicode): True; 0 to 63: False; anything else is error 5.
Private Function ByPage(ByVal Conversion As Long) As Boolean
    If Conversion < 0 Or Conversion > 128 Then RaiseNumber 5
    If Conversion > 64 And Conversion < 128 Then RaiseNumber 5
    ByPage = Conversion >= 64
End Function

' StrConv with a LocaleID.
Public Function StrConverted(Text As String, ByVal Conversion As Long, ByVal LocaleID As Long) As String
    Dim page As Long, s As LongLong, n As LongLong, r As LongLong
    If LocaleID = 1 Or (LocaleID And &HFFFFE3FF) = 0 Then StrConverted = StrConvUser(Text, Conversion): Exit Function
    If LocaleID = 2 Or OrderOfLcid(LocaleID) < 0 Then RaiseNumber 5
    If Not ByPage(Conversion) Then StrConverted = Changed(Text, Conversion): Exit Function
    page = PageOfLcid(LocaleID)
    s = StrPtr(Text)
    n = StrLenB(s)
    If Conversion = 64 Then
        r = StrAlloc(n * 2)
        StrConverted = Shortened(r, SysPageDecode(page, s, n, r) * 2, n * 2)
    Else
        n = n \ 2
        r = StrAlloc(SysPageEncode(page, s, n, 0, 0))
        n = SysPageEncode(page, s, n, r, StrLenB(r))
        StrConverted = StrTake(r)
    End If
End Function

' StrConv without a LocaleID: the user's language. (The compiler calls it, so that a program without LocaleIDs does not hold the
' tables of all code pages; LocaleID is always missing here.)
Public Function StrConvUser(Text As String, ByVal Conversion As Long, Optional ByVal LocaleID As Long) As String
Attribute StrConvUser.UBE_ArgNames = "String Conversion LocaleID"
    Dim s As LongLong, n As LongLong, r As LongLong
    If Not ByPage(Conversion) Then StrConvUser = Changed(Text, Conversion): Exit Function
    s = StrPtr(Text)
    n = StrLenB(s)
    If Conversion = 64 Then
        r = StrAlloc(n * 2)
        StrConvUser = Shortened(r, SysUserDecode(s, n, r) * 2, n * 2)
    Else
        n = n \ 2
        r = StrAlloc(SysUserEncode(s, n, 0, 0))
        n = SysUserEncode(s, n, r, StrLenB(r))
        StrConvUser = StrTake(r)
    End If
End Function

' The first Bytes bytes of the new string at R, which has room for Room.
Private Function Shortened(ByVal R As LongLong, ByVal Bytes As LongLong, ByVal Room As LongLong) As String
    Dim t As LongLong
    If Bytes = Room Then Shortened = StrTake(R): Exit Function
    t = StrAlloc(Bytes)
    MemCopy t, R, Bytes
    StrFree R
    Shortened = StrTake(t)
End Function

' The ANSI code page Windows gives for a locale; 1252 for one that has none.
Public Function PageOfLcid(ByVal Lcid As Long) As Long
    Lcid = Lcid And 65535
    PageOfLcid = 1252
    Select Case Lcid And 1023
    Case &H1E: PageOfLcid = 874
    Case &H11: PageOfLcid = 932
    Case &H12: PageOfLcid = 949
    Case &H4
        Select Case Lcid
        Case &H4, &H804, &H1004, &H7804&: PageOfLcid = 936
        Case Else: PageOfLcid = 950
        End Select
    Case &H5, &HE, &H15, &H18, &H1B, &H1C, &H24, &H42: PageOfLcid = 1250
    Case &H1A
        Select Case Lcid
        Case &H1C1A, &H201A, &H281A, &H301A, &H641A, &H6C1A: PageOfLcid = 1251
        Case Else: PageOfLcid = 1250
        End Select
    Case &H2, &H19, &H22, &H23, &H28, &H2F, &H40, &H44, &H6D, &H85: PageOfLcid = 1251
    Case &H50
        Select Case Lcid
        Case &H850, &HC50, &H7C50
        Case Else: PageOfLcid = 1251
        End Select
    Case &H8: PageOfLcid = 1253
    Case &H1F: PageOfLcid = 1254
    Case &H2C, &H43
        Select Case Lcid
        Case &H82C, &H742C, &H843, &H7843: PageOfLcid = 1251
        Case Else: PageOfLcid = 1254
        End Select
    Case &HD: PageOfLcid = 1255
    Case &H1, &H20, &H29, &H80, &H92: PageOfLcid = 1256
    Case &H46: If Lcid = &H846 Or Lcid = &H7C46 Then PageOfLcid = 1256
    Case &H59: If Lcid <> &H459 Then PageOfLcid = 1256
    Case &H5F: If Lcid = &H45F Then PageOfLcid = 1256
    Case &H8C: If Lcid = &H48C Then PageOfLcid = 1256
    Case &H25, &H26, &H27: PageOfLcid = 1257
    Case &H2A: PageOfLcid = 1258
    End Select
End Function

' ---------------------------------------------------------------- case

' Lower case, and upper case at the start of each word: the first character, and any after a space, U+3000, a control character
' from 9 to 13 or a Chr(0).
Private Function ProperCase(Text As String) As String
    Dim r As LongLong, n As LongLong, k As LongLong, starts As Boolean, u As Long, t As LongLong
    ProperCase = MapCase(Text, False)
    r = StrPtr(ProperCase)
    n = StrLenB(r) \ 2
    t = CaseTable(True)
    starts = True
    For k = 0 To n - 1
        u = UnitAt(r, k)
        If starts Then
            MemInteger(r + k * 2) = MemInteger(t + u * 2)
            If u = &HD801& And k + 1 < n Then
                ' the one alphabet with case beyond U+FFFF that Windows maps
                u = UnitAt(r, k + 1)
                If u >= &HDC28& And u <= &HDC4F& Then PutUnit r, k + 1, u - 40
            End If
        End If
        Select Case u
        Case 0, 9 To 13, 32, &H3000: starts = True
        Case Else: starts = False
        End Select
    Next
End Function

' ---------------------------------------------------------------- width

' The kana Base with the mark (1: voiced, 2: half voiced), or 0 when there is none.
Private Function Marked(ByVal Base As Long, ByVal Mark As Long) As Long
    Dim b As Long
    b = Base
    If b >= &H3041 And b <= &H309E Then b = b + 96     ' (the hiragana lie as the katakana do)
    Select Case b
    Case &H30CF, &H30D2, &H30D5, &H30D8, &H30DB: Marked = Base + Mark
    Case &H30AB, &H30AD, &H30AF, &H30B1, &H30B3, &H30B5, &H30B7, &H30B9, &H30BB, &H30BD, &H30BF, &H30C1, &H30C4, &H30C6, &H30C8, &H30FD
        If Mark = 1 Then Marked = Base + 1
    Case &H30A6: If Mark = 1 Then Marked = Base + 78
    Case &H30EF To &H30F2: If Mark = 1 And Base = b Then Marked = Base + 8
    End Select
End Function

Private Function WideUnit(ByVal U As Long) As Long
    Dim p As Long
    WideUnit = U
    Select Case U
    Case 32: WideUnit = &H3000
    Case 92
    Case 33 To 126: WideUnit = U + &HFEE0&
    Case &HA2 To &HAF, &H20A9
        p = Strings.InStr(1, SIGNS, ChrW$(U))
        If p > 0 Then WideUnit = AscW(Strings.Mid(SIGNS, p + 1, 1))
    Case &HFF61& To &HFF9F&: WideUnit = AscW(Strings.Mid(WIDE_KANA, U - &HFF60&, 1))
    Case &HFFA0&: WideUnit = &H3164
    Case &HFFA1& To &HFFBE&: WideUnit = U - &HFFA1& + &H3131
    Case &HFFC2& To &HFFC7&: WideUnit = U - &HFFC2& + &H314F
    Case &HFFCA& To &HFFCF&: WideUnit = U - &HFFCA& + &H3155
    Case &HFFD2& To &HFFD7&: WideUnit = U - &HFFD2& + &H315B
    Case &HFFDA& To &HFFDC&: WideUnit = U - &HFFDA& + &H3161
    End Select
End Function

' Every character that has a full-width form as that; a kana and the mark after it become one.
Private Function Widened(Text As String) As String
    Dim s As LongLong, n As LongLong, r As LongLong, k As LongLong, q As LongLong, u As Long, last As Long, m As Long
    s = StrPtr(Text)
    n = StrLenB(s) \ 2
    r = StrAlloc(n * 2)
    For k = 0 To n - 1
        u = WideUnit(UnitAt(s, k))
        m = 0
        If u = &H309B Or u = &H3099 Then m = Marked(last, 1)
        If u = &H309C Or u = &H309A Then m = Marked(last, 2)
        If m <> 0 Then
            u = m
            q = q - 1
        End If
        PutUnit r, q, u
        q = q + 1
        last = u
    Next
    Widened = Shortened(r, q * 2, n * 2)
End Function

' The half-width form of U, or U itself; Mark: the half-width mark that follows it, or 0.
Private Function NarrowUnit(ByVal U As Long, ByRef Mark As Long) As Long
    Dim p As Long
    Mark = 0
    NarrowUnit = U
    Select Case U
    Case &H2018, &H2019: NarrowUnit = 39
    Case &H201C, &H201D: NarrowUnit = 34
    Case &H3000: NarrowUnit = 32
    Case &HFF3C&
    Case &HFF01& To &HFF5E&: NarrowUnit = U - &HFEE0&
    Case &HFFE0& To &HFFE6&
        p = Strings.InStr(1, SIGNS, ChrW$(U))
        If p > 0 Then NarrowUnit = AscW(Strings.Mid(SIGNS, p - 1, 1))
    Case &H3131 To &H314E: NarrowUnit = U - &H3131 + &HFFA1&
    Case &H314F To &H3154: NarrowUnit = U - &H314F + &HFFC2&
    Case &H3155 To &H315A: NarrowUnit = U - &H3155 + &HFFCA&
    Case &H315B To &H3160: NarrowUnit = U - &H315B + &HFFD2&
    Case &H3161 To &H3163: NarrowUnit = U - &H3161 + &HFFDA&
    Case &H3164: NarrowUnit = &HFFA0&
    Case &H3099: NarrowUnit = &HFF9E&
    Case &H309A: NarrowUnit = &HFF9F&
    Case &H3001, &H3002, &H300C, &H300D, &H309B, &H309C, &H30A1 To &H30FE
        Select Case U
        Case &H30F4: U = &H30A6: Mark = &HFF9E&
        Case &H30F7 To &H30FA: U = U - 8: Mark = &HFF9E&
        Case &H30A1 To &H30FE
            If Marked(U - 1, 1) = U Then
                U = U - 1: Mark = &HFF9E&
            ElseIf Marked(U - 2, 2) = U Then
                U = U - 2: Mark = &HFF9F&
            End If
        End Select
        p = Strings.InStr(1, WIDE_KANA, ChrW$(U))
        If p > 0 Then NarrowUnit = &HFF60& + p Else NarrowUnit = U
    End Select
End Function

' Every character that has a half-width form as that; a kana with a mark becomes two.
Private Function Narrowed(Text As String) As String
    Dim s As LongLong, n As LongLong, r As LongLong, k As LongLong, q As LongLong, mark As Long
    s = StrPtr(Text)
    n = StrLenB(s) \ 2
    r = StrAlloc(n * 4)
    For k = 0 To n - 1
        PutUnit r, q, NarrowUnit(UnitAt(s, k), mark)
        q = q + 1
        If mark <> 0 Then PutUnit r, q, mark: q = q + 1
    Next
    Narrowed = Shortened(r, q * 2, n * 4)
End Function

' ---------------------------------------------------------------- kana

' The kana from First on (86 of them, and the two repeat signs) as the other kind, Distance away.
Private Function KanaMoved(Text As String, ByVal First As Long, ByVal Distance As Long) As String
    Dim r As LongLong, k As LongLong, u As Long
    KanaMoved = Text
    r = StrPtr(KanaMoved)
    For k = 0 To StrLenB(r) \ 2 - 1
        u = UnitAt(r, k) - First
        If (u >= 0 And u <= 85) Or u = 92 Or u = 93 Then PutUnit r, k, First + u + Distance
    Next
End Function
