Attribute VB_Name = "Formats"
' The engine of Format, FormatNumber, FormatCurrency, FormatPercent, FormatDateTime, MonthName and WeekdayName
' (vb6-lang/12-dates-format.md "The Format engine"). A format is first cut into tokens (Scan), then its tokens write the
' value (PutNumber, WriteDate, PutText). What depends on the user's locale comes from SysLocale, asked for when it is needed.
Option Explicit

Private Const VT_EMPTY As Long = 0
Private Const VT_NULL As Long = 1
Private Const VT_INTEGER As Long = 2
Private Const VT_LONG As Long = 3
Private Const VT_SINGLE As Long = 4
Private Const VT_DOUBLE As Long = 5
Private Const VT_CURRENCY As Long = 6
Private Const VT_DATE As Long = 7
Private Const VT_STRING As Long = 8
Private Const VT_BOOLEAN As Long = 11
Private Const VT_DECIMAL As Long = 14
Private Const VT_BYTE As Long = 17
Private Const VT_LONGLONG As Long = 20
Private Const VT_LONG128 As Long = 128

' the kinds of a format (Work.Kind)
Private Const KD_NONE As Long = 0           ' only literal text
Private Const KD_NUMBER As Long = 2
Private Const KD_DATE As Long = 3
Private Const KD_TEXT As Long = 4

' the tokens; each is 16 bytes: the token, a number N, an address or a count P
Private Const TK_LITERAL As Long = 1        ' N characters at P, of the format
Private Const TK_CHAR As Long = 2           ' the character N, added by Layout
Private Const TK_ZEROS As Long = 3          ' N times 0
Private Const TK_HASHES As Long = 4         ' N times #
Private Const TK_POINT As Long = 5
Private Const TK_EXPONENT As Long = 6       ' N: digits at least, + 256 for e, + 512 to show +
Private Const TK_SYMBOL As Long = 7         ' the currency symbol
Private Const TK_MINUS As Long = 8
Private Const TK_AT As Long = 9             ' N times @
Private Const TK_AND As Long = 10           ' N times &
' the ones of dates
Private Const TK_DAY As Long = 20           ' N: 1 d, 2 dd, 3 ddd, 4 dddd, 5 ddddd, 6 dddddd
Private Const TK_MONTH As Long = 21         ' N: 1 to 4
Private Const TK_YEAR As Long = 22          ' N: 1 the day of the year, 2, 4
Private Const TK_HOUR As Long = 23          ' N: 1 or 2
Private Const TK_HOUR12 As Long = 24
Private Const TK_MINUTE As Long = 25
Private Const TK_SECOND As Long = 26
Private Const TK_NOON As Long = 27          ' N: 1 AM/PM, 2 am/pm, 3 A/P, 4 a/p, 5 the user's own (AMPM)
Private Const TK_WEEK As Long = 28          ' N: 1 the weekday, 2 the week
Private Const TK_QUARTER As Long = 29
Private Const TK_CLOCK As Long = 30         ' ttttt
Private Const TK_GENERAL As Long = 31       ' c
Private Const TK_COLON As Long = 32
Private Const TK_SLASH As Long = 33
Private Const TK_ERA As Long = 34           ' N: g, gg, ggg
Private Const TK_ERAYEAR As Long = 35       ' N: e, ee
Private Const TK_LOCALDAY As Long = 36      ' N: 3 aaa, 4 aaaa
Private Const TK_LOCALMONTH As Long = 37    ' N: 3 ooo, 4 oooo

' what SysLocale is asked for (the numbers of Windows)
Private Const LC_NAME As Long = &H5C
Private Const LC_POINT As Long = &HE
Private Const LC_THOUSANDS As Long = &HF
Private Const LC_GROUPS As Long = &H10
Private Const LC_DIGITS As Long = &H11
Private Const LC_LEADZERO As Long = &H12
Private Const LC_NEGNUMBER As Long = &H1010
Private Const LC_MINUS As Long = &H51
Private Const LC_SYMBOL As Long = &H14
Private Const LC_MONPOINT As Long = &H16
Private Const LC_MONTHOUSANDS As Long = &H17
Private Const LC_MONGROUPS As Long = &H18
Private Const LC_MONDIGITS As Long = &H19
Private Const LC_CURRENCY As Long = &H1B
Private Const LC_NEGCURRENCY As Long = &H1C
Private Const LC_DATESEP As Long = &H1D
Private Const LC_TIMESEP As Long = &H1E
Private Const LC_SHORTDATE As Long = &H1F
Private Const LC_LONGDATE As Long = &H20
Private Const LC_TIMEFORMAT As Long = &H1003
Private Const LC_AM As Long = &H28
Private Const LC_PM As Long = &H29
Private Const LC_NOONFIRST As Long = &H1005
Private Const LC_CALENDAR As Long = &H1009
Private Const LC_DAY As Long = &H2A                 ' Monday; the others follow
Private Const LC_SHORTDAY As Long = &H31
Private Const LC_MONTH As Long = &H38               ' January
Private Const LC_SHORTMONTH As Long = &H44
Private Const LC_GENITIVE As Long = &H10000000

' the languages with rules of their own; the letters of their names as a number
Private Const LG_CHINESE As Long = 31336    ' zh
Private Const LG_JAPANESE As Long = 27233   ' ja
Private Const LG_KOREAN As Long = 27503     ' ko
Private Const LG_THAI As Long = 29800       ' th
Private Const LG_POLISH As Long = 28780     ' pl
Private Const LG_RUSSIAN As Long = 29301    ' ru

Private Const STYLE_FORMAT As Long = 0
Private Const STYLE_NUMBER As Long = 1
Private Const STYLE_CURRENCY As Long = 2

Private Kept(0 To 255) As LongLong          ' the texts of the locale that were asked for (LocaleText)

Private Type Box
    Word As LongLong
    Value As LongLong
    More As LongLong
End Type

Private Type ErrBox
    A As LongLong
    B As LongLong
    C As LongLong
    D As LongLong
    E As LongLong
    F As LongLong
End Type

' One section of a format.
Private Type Section
    First As Long           ' its first token
    Last As Long            ' its last one (below First: the section is empty)
    Percents As Long
    Scaling As Long         ' the commas that each divide by 1000
    Before As Long          ' digit places before the point (or, in a text, all its places)
    BeforeE As Long         ' of them the ones before the exponent; places after it go on with the digits
    After As Long
    Grouped As Boolean
    Exponent As Boolean
    Lower As Boolean        ' <
    Upper As Boolean        ' >
    FromLeft As Boolean     ' !
End Type

' All of one call.
Private Type Work
    Near(0 To 99) As LongLong   ' room for a short format's tokens, the digits and a short text
    ' the text that is made
    Out As LongLong
    Used As LongLong        ' characters
    Room As LongLong
    Hold As String          ' the same as Near for a long format
    Hold2 As String         ' a larger room
    ' the tokens
    Toks As LongLong
    Count As Long
    Kind As Long
    Sections As Long
    S(1 To 4) As Section
    FirstDay As Long
    FirstWeek As Long
    Style As Long
    ' the number: N digits (one per byte, no zeros at either end) * 10^E
    Digs As LongLong
    N As LongLong
    E As LongLong
    Neg As Boolean
    DigHold As String
    MinusDue As Boolean
    Whole As LongLong       ' the digits' places before the point
    Places As LongLong      ' places before the point still to write
    Exponent As Boolean
    PlacesE As LongLong     ' of them the ones after the exponent, which are in no group
    Extra As LongLong       ' of them the ones the format has no place for
    Decimals As LongLong    ' places after the point written
    Hashes As LongLong      ' # after the digits, written if a 0 follows
    Printed As Boolean
    PastPoint As Boolean
    GroupSize As Long
    GroupMark As Long
    ' the date
    Day As LongLong
    Secs As LongLong
    Y As LongLong
    M As LongLong
    D As LongLong
    Hijri As Boolean
    DayShown As Boolean
    WideYear As Boolean     ' in General Date: a year outside the window of two digits is shown with four
    Lang As Long            ' the user's language, one of the LG numbers (NeedLanguage)
End Type

' ---------------------------------------------------------------- writing

Private Sub Start(W As Work, ByVal Tokens As LongLong)
    Dim s As LongLong
    ' Tokens tokens, 40 digits, 100 characters
    s = VarPtr(W.Near(0))
    If Tokens * 16 + 240 > 800 Then
        s = StrAlloc(Tokens * 16 + 240)
        MemLongLong(VarPtr(W.Hold)) = s
    End If
    W.Toks = s
    W.Digs = s + Tokens * 16
    W.Out = W.Digs + 40
    W.Room = 100
End Sub

' Makes room for N more characters.
Private Sub Need(W As Work, ByVal N As LongLong)
    Dim s As LongLong, r As LongLong
    If W.Used + N <= W.Room Then Exit Sub
    r = (W.Used + N) * 2
    s = StrAlloc(r * 2)
    MemCopy s, W.Out, W.Used * 2
    W.Hold2 = ""
    StrFree MemLongLong(VarPtr(W.Hold2))
    MemLongLong(VarPtr(W.Hold2)) = s
    W.Out = s
    W.Room = r
End Sub

Private Sub PutChar(W As Work, ByVal U As Long)
    If W.Used >= W.Room Then Need W, 1
    If U > 32767 Then U = U - 65536
    MemInteger(W.Out + W.Used * 2) = U
    W.Used = W.Used + 1
End Sub

Private Sub PutRun(W As Work, ByVal P As LongLong, ByVal N As LongLong)
    If N <= 0 Then Exit Sub
    If W.Used + N > W.Room Then Need W, N
    MemCopy W.Out + W.Used * 2, P, N * 2
    W.Used = W.Used + N
End Sub

Private Sub PutString(W As Work, ByVal S As String)
    PutRun W, StrPtr(S), Len(S)
End Sub

' N, which is not negative, with at least Width digits.
Private Sub PutWhole(W As Work, ByVal N As LongLong, ByVal Width As Long)
    Dim k As Long, t As LongLong, p As LongLong, u As Long
    If N < 100 And Width < 3 Then       ' the most of them
        u = N
        If W.Used + 2 > W.Room Then Need W, 2
        p = W.Out + W.Used * 2
        If u > 9 Or Width = 2 Then
            MemInteger(p) = 48 + u \ 10
            MemInteger(p + 2) = 48 + u Mod 10
            W.Used = W.Used + 2
        Else
            MemInteger(p) = 48 + u
            W.Used = W.Used + 1
        End If
        Exit Sub
    End If
    k = 1
    t = N \ 10
    Do While t > 0
        k = k + 1
        t = t \ 10
    Loop
    If k < Width Then k = Width
    Need W, k
    p = W.Out + (W.Used + k) * 2
    W.Used = W.Used + k
    Do While k > 0
        p = p - 2
        MemInteger(p) = 48 + N Mod 10
        N = N \ 10
        k = k - 1
    Loop
End Sub

' The text that was made.
Private Function Taken(W As Work) As String
    Dim r As LongLong
    r = StrAlloc(W.Used * 2)
    If W.Used > 0 Then MemCopy r, W.Out, W.Used * 2
    Taken = StrTake(r)
End Function

' ---------------------------------------------------------------- the user's locale

' The locale's text What. It is asked from the system once and kept until the system reports a change of the settings. The
' result is only lent: the texts stay where they are for the rest of the program, as another thread can be reading them.
' (A text in memory: the state of the settings it belongs to, its bytes, then the text itself, where the result points.)
Private Function LocaleText(ByVal What As Long) As LongLong
    Dim k As Long, p As LongLong, q As LongLong, old As LongLong, s As String, age As LongLong
    k = What And 255
    If What >= LC_GENITIVE Then k = k + 128 Else If What > 255 Then k = k + 96
    age = SysLocaleAge()
    old = AtomicAdd(Kept(k), 0)
    If old <> 0 Then
        If MemLongLong(old) = age Then LocaleText = old + 16: Exit Function
    End If
    s = SysLocale(What)
    p = MemAlloc(18 + Len(s) * 2)
    MemLongLong(p) = age
    MemLongLong(p + 8) = Len(s) * 2
    If Len(s) > 0 Then MemCopy p + 16, StrPtr(s), Len(s) * 2
    MemInteger(p + 16 + Len(s) * 2) = 0
    q = AtomicCompareExchange(Kept(k), p, old)
    If q <> old Then MemFree p: p = q       ' (another thread was first)
    LocaleText = p + 16
End Function

Private Function LocaleString(ByVal What As Long) As String
    LocaleString = StrTake(StrCopy(LocaleText(What)))
End Function

Private Sub PutLocale(W As Work, ByVal What As Long)
    Dim p As LongLong
    p = LocaleText(What)
    PutRun W, p, StrLenB(p) \ 2
End Sub

' The first character of a locale's text, 0 when it is empty.
Private Function FirstOf(ByVal What As Long) As Long
    FirstOf = MemInteger(LocaleText(What)) And &HFFFF&
End Function

Private Function NumberOf(ByVal What As Long) As Long
    Dim p As LongLong, u As Long
    p = LocaleText(What)
    Do
        u = MemInteger(p)
        If u < 48 Or u > 57 Then Exit Function
        NumberOf = NumberOf * 10 + u - 48
        p = p + 2
    Loop
End Function

' Sets the user's language: the letters of the locale's name before its "-" as a number.
Private Sub NeedLanguage(W As Work)
    Dim p As LongLong, u As Long
    If W.Lang <> 0 Then Exit Sub
    p = LocaleText(LC_NAME)
    Do
        u = MemInteger(p)
        If u = 0 Or u = 45 Or W.Lang > 65535 Then Exit Do
        W.Lang = W.Lang * 256 + u
        p = p + 2
    Loop
    If W.Lang = 0 Then W.Lang = 1
End Sub

' Chinese, Japanese and Korean: their month and day names in a format are the English ones.
Private Function IsEastAsian(W As Work) As Boolean
    NeedLanguage W
    IsEastAsian = W.Lang = LG_CHINESE Or W.Lang = LG_JAPANESE Or W.Lang = LG_KOREAN
End Function

Private Function EnglishDay(ByVal Weekday0 As Long) As String
    Select Case Weekday0
    Case 0: EnglishDay = "Sunday"
    Case 1: EnglishDay = "Monday"
    Case 2: EnglishDay = "Tuesday"
    Case 3: EnglishDay = "Wednesday"
    Case 4: EnglishDay = "Thursday"
    Case 5: EnglishDay = "Friday"
    Case Else: EnglishDay = "Saturday"
    End Select
End Function

Private Function EnglishMonth(ByVal M As Long) As String
    Select Case M
    Case 1: EnglishMonth = "January"
    Case 2: EnglishMonth = "February"
    Case 3: EnglishMonth = "March"
    Case 4: EnglishMonth = "April"
    Case 5: EnglishMonth = "May"
    Case 6: EnglishMonth = "June"
    Case 7: EnglishMonth = "July"
    Case 8: EnglishMonth = "August"
    Case 9: EnglishMonth = "September"
    Case 10: EnglishMonth = "October"
    Case 11: EnglishMonth = "November"
    Case Else: EnglishMonth = "December"
    End Select
End Function

' The months of the Hijri calendar, in Arabic for every locale, as VB6 has them.
Private Function HijriMonth(ByVal M As Long) As String
    Select Case M
    Case 1: HijriMonth = "محرم"
    Case 2: HijriMonth = "صفر"
    Case 3: HijriMonth = "ربيع الاول"
    Case 4: HijriMonth = "ربيع الثاني"
    Case 5: HijriMonth = "جمادى الاولى"
    Case 6: HijriMonth = "جمادى الثانية"
    Case 7: HijriMonth = "رجب"
    Case 8: HijriMonth = "شعبان"
    Case 9: HijriMonth = "رمضان"
    Case 10: HijriMonth = "شوال"
    Case 11: HijriMonth = "ذو القعدة"
    Case Else: HijriMonth = "ذو الحجة"
    End Select
End Function

' What LocaleText is asked for the name of a day, 0 = Sunday.
Private Function LocalDay(ByVal Weekday0 As Long, ByVal Short As Boolean) As Long
    If Short Then LocalDay = LC_SHORTDAY + (Weekday0 + 6) Mod 7 Else LocalDay = LC_DAY + (Weekday0 + 6) Mod 7
End Function

' Writes the short name of a month, without the point some locales have at its end (as VB6; Thai keeps it).
Private Sub PutShortMonth(W As Work, ByVal M As Long)
    Dim p As LongLong, n As LongLong
    p = LocaleText(LC_SHORTMONTH + M - 1)
    n = StrLenB(p) \ 2
    If n > 1 Then
        If MemInteger(p + n * 2 - 2) = 46 Then
            NeedLanguage W
            If W.Lang <> LG_THAI Then n = n - 1
        End If
    End If
    PutRun W, p, n
End Sub

' Writes the full name of a month; after a day Polish and Russian have another form of it.
Private Sub PutFullMonth(W As Work, ByVal M As Long)
    If W.DayShown Then
        NeedLanguage W
        If W.Lang = LG_POLISH Or W.Lang = LG_RUSSIAN Then PutLocale W, LC_GENITIVE Or (LC_MONTH + M - 1): Exit Sub
    End If
    PutLocale W, LC_MONTH + M - 1
End Sub

' ---------------------------------------------------------------- the tokens of a format

Private Sub AddToken(W As Work, ByVal Token As Long, ByVal N As Long, ByVal P As LongLong)
    Dim t As LongLong
    t = W.Toks + W.Count * 16
    MemLong(t) = Token
    MemLong(t + 4) = N
    MemLongLong(t + 8) = P
    W.Count = W.Count + 1
End Sub

' N characters of the format at P as they are; one run with the literal before it when they follow it.
Private Sub AddLiteral(W As Work, ByVal P As LongLong, ByVal N As Long)
    Dim t As LongLong
    If W.Count >= W.S(W.Sections).First Then
        t = W.Toks + W.Count * 16 - 16
        If MemLong(t) = TK_LITERAL Then
            If MemLongLong(t + 8) + MemLong(t + 4) * 2 = P Then MemLong(t + 4) = MemLong(t + 4) + N: Exit Sub
        End If
    End If
    AddToken W, TK_LITERAL, N, P
End Sub

Private Sub OpenSection(W As Work)
    W.Sections = W.Sections + 1
    W.S(W.Sections).First = W.Count
    W.S(W.Sections).Last = W.Count - 1
End Sub

' The kind that a character gives a format, 0 when it gives none.
Private Function KindOf(ByVal U As Long) As Long
    Select Case U
    Case 48, 35, 46: KindOf = KD_NUMBER                                             ' 0 # .
    Case 64, 38, 60, 62, 33: KindOf = KD_TEXT                                       ' @ & < > !
    Case 58, 47: KindOf = KD_DATE                                                   ' : /
    Case 65 To 90, 97 To 122
        Select Case U Or 32
        Case 100, 109, 121, 104, 110, 115, 116, 119, 113, 99, 97, 103, 111          ' d m y h n s t w q c a g o
            KindOf = KD_DATE
        End Select
    End Select
End Function

' How often the character at P is repeated there, in upper or lower case; not past Last, at most Most times.
Private Function RunAt(ByVal P As LongLong, ByVal Last As LongLong, ByVal Most As Long) As Long
    Dim u As Long
    u = MemInteger(P) Or 32
    Do
        RunAt = RunAt + 1
        P = P + 2
        If P > Last Or RunAt = Most Then Exit Function
    Loop While (MemInteger(P) Or 32) = u
End Function

' Whether the text at P goes on with Word, which is in lower case.
Private Function GoesOn(ByVal P As LongLong, ByVal Last As LongLong, Word As String) As Boolean
    Dim i As LongLong, u As Long
    If P + Len(Word) * 2 - 2 > Last Then Exit Function
    For i = 0 To Len(Word) - 1
        u = MemInteger(P + i * 2)
        If u >= 65 And u <= 90 Then u = u + 32
        If u <> MemInteger(StrPtr(Word) + i * 2) Then Exit Function
    Next
    GoesOn = True
End Function

' Cuts the format of N characters at P into tokens. The first character that belongs to a kind decides the kind of the whole
' format; the characters of other kinds are literal text then.
Private Sub Scan(W As Work, ByVal P As LongLong, ByVal N As LongLong)
    Dim last As LongLong, u As Long, k As Long, q As LongLong, c As Long
    Dim point As Boolean, commaAt As Long, commas As Long
    Dim lastHour As Long, minutes As Boolean, noon As Boolean
    last = P + N * 2 - 2
    OpenSection W
    commaAt = -1
    lastHour = -1
    Do While P <= last
        u = MemInteger(P)
        k = KindOf(u)
        If k <> 0 Then
            If W.Kind = 0 Then
                ' a, g, o and t can be letters like any other
                If k = KD_DATE And ((u Or 32) = 97 Or (u Or 32) = 103 Or (u Or 32) = 111 Or (u Or 32) = 116) Then
                    If DateLetter(W, P, last) Then W.Kind = KD_DATE
                Else
                    W.Kind = k
                End If
            End If
            If k <> W.Kind Then u = 0
        End If
        With W.S(W.Sections)
        c = 1               ' the characters used up
        Select Case u
        Case 0: AddLiteral W, P, 1
        Case 48, 35         ' 0 #
            Do While P + c * 2 <= last
                If MemInteger(P + c * 2) <> u Then Exit Do
                c = c + 1
            Loop
            If u = 48 Then AddToken W, TK_ZEROS, c, 0 Else AddToken W, TK_HASHES, c, 0
            If point Then .After = .After + c Else .Before = .Before + c
        Case 46             ' .
            If point Or .Exponent Then AddLiteral W, P, 1 Else AddToken W, TK_POINT, 0, 0: point = True
        Case 44             ' ,
            If W.Kind <> KD_NUMBER Then
                AddLiteral W, P, 1
            ElseIf Not point And Not .Exponent Then
                If .Before = commaAt Then
                    commas = commas + 1
                Else
                    If commaAt >= 0 Then .Grouped = True
                    commaAt = .Before
                    commas = 1
                End If
            End If
        Case 37             ' %
            AddLiteral W, P, 1
            If W.Kind = KD_NUMBER Then .Percents = .Percents + 1
        Case 69, 101        ' E e
            k = 0
            If W.Kind = KD_NUMBER And Not .Exponent And P < last Then k = MemInteger(P + 2)
            If W.Kind = 0 Then If IsEastAsian(W) Then W.Kind = KD_DATE
            If k = 43 Or k = 45 Then
                c = 2
                .Exponent = True
                .BeforeE = .Before
                q = ExponentPlaces(P + 4, last, c)
                If u = 101 Then q = q + 256
                If k = 43 Then q = q + 512
                AddToken W, TK_EXPONENT, q, 0
            ElseIf W.Kind = KD_DATE Then
                If IsEastAsian(W) Then
                    c = RunAt(P, last, 2)
                    AddToken W, TK_ERAYEAR, c, 0
                    minutes = False
                Else
                    AddLiteral W, P, 1
                End If
            Else
                AddLiteral W, P, 1
            End If
        Case 34             ' "
            q = P + 2
            Do While q <= last
                If MemInteger(q) = 34 Then Exit Do
                q = q + 2
            Loop
            AddToken W, TK_LITERAL, (q - P) \ 2 - 1, P + 2
            c = (q - P) \ 2 + 1
        Case 92             ' \
            c = 2
            If P < last Then AddLiteral W, P + 2, 1
        Case 42             ' *
            c = 2
        Case 91             ' [
            Do While P + c * 2 <= last
                c = c + 1
                If MemInteger(P + c * 2 - 2) = 93 Then Exit Do
            Loop
        Case 59             ' ;
            .Last = W.Count - 1
            CloseCommas W, commaAt, commas
            If W.Sections = 4 Then Exit Sub
            OpenSection W
            point = False
            commaAt = -1
            commas = 0
        Case 64, 38         ' @ &
            Do While P + c * 2 <= last
                If MemInteger(P + c * 2) <> u Then Exit Do
                c = c + 1
            Loop
            If u = 64 Then AddToken W, TK_AT, c, 0 Else AddToken W, TK_AND, c, 0
            .Before = .Before + c
        Case 60: .Lower = True
        Case 62: .Upper = True
        Case 33: .FromLeft = True
        Case 58: AddToken W, TK_COLON, 0, 0
        Case 47: AddToken W, TK_SLASH, 0, 0
        Case Else
            If k = KD_DATE Then
                q = W.Count
                c = DateToken(W, P, last, lastHour, minutes, noon)
                If c = 0 Then
                    c = 1
                    AddLiteral W, P, 1
                ElseIf MemLong(W.Toks + q * 16) = TK_HOUR Or MemLong(W.Toks + q * 16) = TK_HOUR12 Then
                    minutes = True
                Else
                    minutes = False
                End If
            Else
                AddLiteral W, P, 1
            End If
        End Select
        End With
        P = P + c * 2
    Loop
    W.S(W.Sections).Last = W.Count - 1
    CloseCommas W, commaAt, commas
End Sub

' The commas of the section that ends: those at the point divide by 1000, others group the digits.
Private Sub CloseCommas(W As Work, ByVal At As Long, ByVal Commas As Long)
    If At < 0 Then Exit Sub
    With W.S(W.Sections)
        If At = .Before Or (.Exponent And At = .BeforeE) Then .Scaling = Commas Else .Grouped = True
    End With
End Sub

' The digits an exponent has at least (0 to 3); its 0 and # at P are used up (C counts them).
Private Function ExponentPlaces(ByVal P As LongLong, ByVal Last As LongLong, ByRef C As Long) As Long
    Dim u As Long, hash As Boolean, early As Boolean
    Do While P <= Last
        u = MemInteger(P)
        If u = 35 Then
            hash = True
        ElseIf u = 48 Then
            If ExponentPlaces < 3 Then ExponentPlaces = ExponentPlaces + 1
            If ExponentPlaces = 1 Then early = hash
        Else
            Exit Do
        End If
        C = C + 1
        P = P + 2
    Loop
    ' #0 is 00
    If ExponentPlaces = 1 And early Then ExponentPlaces = 2
End Function

' Whether the a, g, o or t at P starts a token: AM/PM and its kin in every language, eras and local names in some.
Private Function DateLetter(W As Work, ByVal P As LongLong, ByVal Last As LongLong) As Boolean
    Select Case MemInteger(P) Or 32
    Case 97
        DateLetter = GoesOn(P, Last, "am/pm") Or GoesOn(P, Last, "ampm") Or GoesOn(P, Last, "a/p")
        If Not DateLetter Then If RunAt(P, Last, 3) = 3 Then DateLetter = IsEastAsian(W)
    Case 116: DateLetter = RunAt(P, Last, 5) = 5
    Case 103
        DateLetter = IsEastAsian(W)
        If Not DateLetter Then DateLetter = (W.Lang = LG_THAI)
    Case Else
        If RunAt(P, Last, 3) = 3 Then DateLetter = IsEastAsian(W)
    End Select
End Function

' Adds the token of a date that starts at P and gives the characters it has, 0 when the letter there is none. Minutes: an
' hour is before it with only separators and literal text between, so that m is the minute.
Private Function DateToken(W As Work, ByVal P As LongLong, ByVal Last As LongLong, ByRef LastHour As Long, _
    ByVal Minutes As Boolean, ByRef Noon As Boolean) As Long
    Dim u As Long, n As Long
    u = MemInteger(P)
    Select Case u Or 32
    Case 100: n = RunAt(P, Last, 6): AddToken W, TK_DAY, n, 0                       ' d
    Case 109                                                                        ' m
        n = RunAt(P, Last, 4)
        If n < 3 And Minutes Then AddToken W, TK_MINUTE, n, 0 Else AddToken W, TK_MONTH, n, 0
    Case 121                                                                        ' y
        n = RunAt(P, Last, 4)
        If n = 3 Then n = 2
        AddToken W, TK_YEAR, n, 0
    Case 104                                                                        ' h
        n = RunAt(P, Last, 2)
        LastHour = W.Count
        If Noon Then AddToken W, TK_HOUR12, n, 0 Else AddToken W, TK_HOUR, n, 0
    Case 110: n = RunAt(P, Last, 2): AddToken W, TK_MINUTE, n, 0                    ' n
    Case 115: n = RunAt(P, Last, 2): AddToken W, TK_SECOND, n, 0                    ' s
    Case 119: n = RunAt(P, Last, 2): AddToken W, TK_WEEK, n, 0                      ' w
    Case 113: n = 1: AddToken W, TK_QUARTER, 0, 0                                   ' q
    Case 99: n = 1: AddToken W, TK_GENERAL, 0, 0                                    ' c
    Case 116                                                                        ' t
        If RunAt(P, Last, 5) = 5 Then n = 5: AddToken W, TK_CLOCK, 0, 0
    Case 97                                                                         ' a
        If GoesOn(P, Last, "am/pm") Then
            n = 5
            If u = 65 Then AddToken W, TK_NOON, 1, 0 Else AddToken W, TK_NOON, 2, 0
        ElseIf GoesOn(P, Last, "ampm") Then
            n = 4
            AddToken W, TK_NOON, 5, 0
        ElseIf GoesOn(P, Last, "a/p") Then
            n = 3
            If u = 65 Then AddToken W, TK_NOON, 3, 0 Else AddToken W, TK_NOON, 4, 0
        ElseIf DateLetter(W, P, Last) Then
            n = RunAt(P, Last, 4)
            AddToken W, TK_LOCALDAY, n, 0
            DateToken = n
            Exit Function
        End If
        If n > 0 Then
            Noon = True
            If LastHour >= 0 Then MemLong(W.Toks + LastHour * 16) = TK_HOUR12
        End If
    Case 103                                                                        ' g
        If DateLetter(W, P, Last) Then n = RunAt(P, Last, 3): AddToken W, TK_ERA, n, 0
    Case 111                                                                        ' o
        If DateLetter(W, P, Last) Then n = RunAt(P, Last, 4): AddToken W, TK_LOCALMONTH, n, 0
    End Select
    DateToken = n
End Function

' ---------------------------------------------------------------- the digits of a value

' N * 10^E
Private Sub WholeDigits(W As Work, ByVal N As LongLong, ByVal E As LongLong)
    Dim p As LongLong, z As LongLong
    W.Neg = N < 0
    If N > 0 Then N = -N
    p = W.Digs + 40
    z = p
    Do While N <> 0
        p = p - 1
        MemByte(p) = -(N Mod 10)
        N = N \ 10
    Loop
    W.N = z - p
    W.E = E
    Do While W.N > 0
        If MemByte(p + W.N - 1) <> 0 Then Exit Do
        W.N = W.N - 1
        W.E = W.E + 1
    Loop
    W.Digs = p
End Sub

' The digits of the number in the text at S (NumScan's rules, all of them are kept); a % after it divides by 100.
' False when the text is no number; Err stays as it was.
Private Function TextDigits(W As Work, ByVal S As LongLong) As Boolean
    Dim e As ErrBox, n As LongLong, d As LongLong, cnt As LongLong, pwr As LongLong, neg As Boolean, t As String, u As Long, h As Double
    n = StrLenB(S) \ 2
    If n = 0 Then Exit Function
    ErrSave VarPtr(e)
    On Error GoTo NotOne
    Do While n > 0
        u = MemInteger(S + n * 2 - 2)
        If Not IsNumBlank(u) Then Exit Do
        n = n - 1
    Loop
    If u = 37 And n > 1 Then
        t = StrRepeatUnit(n - 1, 32)
        MemCopy StrPtr(t), S, (n - 1) * 2
        S = StrPtr(t)
        pwr = -2
    End If
    If NumScan(S, n, d, cnt, pwr, neg) > 0 Then
        If pwr <> 0 Then GoTo Done
        MemLongLong(VarPtr(h)) = StrToDouble(S, False)
        WholeDigits W, h, 0
    Else
        MemLongLong(VarPtr(W.DigHold)) = StrAlloc(cnt + 1)
        W.Digs = MemLongLong(VarPtr(W.DigHold))
        If cnt > 0 Then MemCopy W.Digs, d, cnt
        MemFree d
        W.N = cnt
        W.E = pwr
        W.Neg = neg And cnt > 0
    End If
    TextDigits = True
    GoTo Done
NotOne:
    Resume Done
Done:
    TerminateEnd 0, VarPtr(e)
End Function

' The digits of the Variant at V. False: it is a text that is no number (then nothing is there), or an infinity (Odd is its text).
Private Function ValueDigits(W As Work, ByVal V As LongLong, ByRef Odd As String) As Boolean
    Dim d As Double, x As Long, n As LongLong, k As Long, bits As LongLong
    ValueDigits = True
    Select Case MemInteger(V)
    Case VT_INTEGER: WholeDigits W, MemInteger(V + 8), 0
    Case VT_LONG: WholeDigits W, MemLong(V + 8), 0
    Case VT_LONGLONG: WholeDigits W, MemLongLong(V + 8), 0
    Case VT_BYTE: WholeDigits W, MemByte(V + 8), 0
    Case VT_BOOLEAN: WholeDigits W, MemInteger(V + 8) <> 0, 0
    Case VT_CURRENCY: WholeDigits W, MemLongLong(V + 8), -4
    Case VT_SINGLE, VT_DOUBLE, VT_DATE
        If MemInteger(V) = VT_SINGLE Then
            d = VarToDouble(V, False, 0)
            k = 7
        Else
            MemLongLong(VarPtr(d)) = MemLongLong(V + 8)
            k = 15
        End If
        bits = MemLongLong(VarPtr(d)) And 9223372036854775807^
        If bits \ 4503599627370496^ = 2047 Then
            Odd = StrTake(VarToStr(V, 0))
            ValueDigits = False
        ElseIf bits = 0 Then
            WholeDigits W, 0, 0
        Else
            n = DoubleDigits(bits, k, x)
            If d < 0 Then n = -n
            WholeDigits W, n, x - k + 1
        End If
    Case Else
        Dim t As String
        t = StrTake(VarToStr(V, 0))
        ValueDigits = TextDigits(W, StrPtr(t))
    End Select
End Function

' Rounds the digits to the first Keep of them, a half away from zero.
Private Sub RoundDigits(W As Work, ByVal Keep As LongLong)
    Dim p As LongLong, up As Boolean
    If Keep < 0 Then Keep = 0
    If Keep >= W.N Then Exit Sub
    up = MemByte(W.Digs + Keep) >= 5
    W.E = W.E + W.N - Keep
    W.N = Keep
    If up Then
        Do While W.N > 0
            p = W.Digs + W.N - 1
            If MemByte(p) < 9 Then MemByte(p) = MemByte(p) + 1: Exit Do
            W.N = W.N - 1
            W.E = W.E + 1
        Loop
        If W.N = 0 Then MemByte(W.Digs) = 1: W.N = 1: Exit Sub
    End If
    Do While W.N > 0
        If MemByte(W.Digs + W.N - 1) <> 0 Then Exit Do
        W.N = W.N - 1
        W.E = W.E + 1
    Loop
End Sub

' ---------------------------------------------------------------- numbers

Private Function IsFilled(W As Work, ByVal K As Long) As Boolean
    If K <= W.Sections Then IsFilled = W.S(K).Last >= W.S(K).First
End Function

' The section for zero: the third, or the first.
Private Function ZeroSection(W As Work) As Long
    W.N = 0
    W.E = 0
    W.Neg = False
    If IsFilled(W, 3) Then ZeroSection = 3 Else ZeroSection = 1
End Function

' Writes the number of W with its section K; K 0: the one for its sign.
Private Sub PutNumber(W As Work, ByVal K As Long)
    Dim i As Long, t As LongLong, n As Long, x As LongLong
    If K = 0 Then
        If W.N = 0 Then
            K = ZeroSection(W)
        ElseIf W.Neg And IsFilled(W, 2) Then
            K = 2
            W.Neg = False
        Else
            K = 1
        End If
    End If
    With W.S(K)
        If W.N > 0 Then
            W.E = W.E + 2 * .Percents - 3 * .Scaling
            If .Exponent Then RoundDigits W, .Before + .After Else RoundDigits W, .After + W.E + W.N
        End If
    End With
    If Not W.S(K).Exponent And W.S(K).Before + W.S(K).After > 0 And W.S(K).After + W.E + W.N <= 0 Then K = ZeroSection(W)
    With W.S(K)
        If W.N > 0 Then x = W.E + W.N - .BeforeE
        If .Exponent Then
            W.Whole = .Before
            W.Places = .Before
            W.PlacesE = .Before - .BeforeE
            W.Exponent = True
        Else
            W.Whole = W.E + W.N
            W.Places = .Before
            If W.Whole > .Before Then W.Places = W.Whole: W.Extra = W.Whole - .Before
        End If
        W.MinusDue = W.Neg
        If .Grouped Then NeedGroups W
        For i = .First To .Last
            t = W.Toks + i * 16
            n = MemLong(t + 4)
            Select Case MemLong(t)
            Case TK_LITERAL
                If W.MinusDue Then PutMinus W
                PutRun W, MemLongLong(t + 8), n
            Case TK_CHAR: PutChar W, n
            Case TK_ZEROS, TK_HASHES
                If W.PastPoint Then PutDecimals W, n, MemLong(t) = TK_ZEROS Else PutPlaces W, n + W.Extra, MemLong(t) = TK_ZEROS
            Case TK_POINT
                If W.MinusDue Then PutMinus W
                W.GroupSize = 0
                If W.Places > 0 Then PutPlaces W, W.Places, False
                If W.Style = STYLE_CURRENCY Then PutChar W, FirstOf(LC_MONPOINT) Else PutChar W, FirstOf(LC_POINT)
                W.PastPoint = True
            Case TK_EXPONENT
                If n And 256 Then PutChar W, 101 Else PutChar W, 69
                If x < 0 Then
                    PutChar W, 45
                ElseIf n And 512 Then
                    PutChar W, 43
                End If
                PutWhole W, Abs(x), n And 255
            Case TK_SYMBOL: PutLocale W, LC_SYMBOL
            Case TK_MINUS: PutChar W, FirstOf(LC_MINUS)
            End Select
        Next
    End With
End Sub

Private Sub PutMinus(W As Work)
    W.MinusDue = False
    PutChar W, FirstOf(LC_MINUS)
End Sub

Private Sub NeedGroups(W As Work)
    Select Case W.Style
    Case STYLE_NUMBER: W.GroupSize = NumberOf(LC_GROUPS)
    Case STYLE_CURRENCY: W.GroupSize = NumberOf(LC_MONGROUPS)
    Case Else: W.GroupSize = 3
    End Select
    If W.Style = STYLE_CURRENCY Then
        W.GroupMark = FirstOf(LC_MONTHOUSANDS)
    Else
        W.GroupMark = FirstOf(LC_THOUSANDS)
        If W.GroupMark = FirstOf(LC_POINT) Then W.GroupMark = 0
    End If
    If W.GroupMark = 0 Then W.GroupSize = 0
End Sub

' Count places before the point; Zero: a leading place shows 0.
Private Sub PutPlaces(W As Work, ByVal Count As LongLong, ByVal Zero As Boolean)
    Dim i As LongLong
    W.Extra = 0
    ' (a zero with an exponent shows all its places, as VB6)
    If W.N = 0 And W.Exponent Then Zero = True
    Do While Count > 0
        i = W.Whole - W.Places          ' the digit of this place
        If W.MinusDue Then PutMinus W
        If i < 0 Then
            If Zero Or W.Printed Then PutChar W, 48: W.Printed = True
        Else
            If i < W.N Then PutChar W, 48 + MemByte(W.Digs + i): W.Printed = True Else If Zero Or W.Printed Then PutChar W, 48: W.Printed = True
        End If
        If W.Printed And W.GroupSize > 0 And W.Places - W.PlacesE > 1 Then
            If (W.Places - W.PlacesE - 1) Mod W.GroupSize = 0 Then PutChar W, W.GroupMark
        End If
        W.Places = W.Places - 1
        Count = Count - 1
    Loop
End Sub

' Count places after the point; Zero: 0 is shown where there are no more digits.
Private Sub PutDecimals(W As Work, ByVal Count As LongLong, ByVal Zero As Boolean)
    Dim i As LongLong
    Do While Count > 0
        i = W.Whole + W.Decimals
        W.Decimals = W.Decimals + 1
        If i < W.N Then
            If i < 0 Then PutChar W, 48 Else PutChar W, 48 + MemByte(W.Digs + i)
        ElseIf Zero Then
            Do While W.Hashes > 0
                PutChar W, 48
                W.Hashes = W.Hashes - 1
            Loop
            PutChar W, 48
        Else
            W.Hashes = W.Hashes + 1
        End If
        Count = Count - 1
    Loop
End Sub

' The number at V as CStr writes it, with the user's own point and minus.
Private Function LocalNumber(ByVal V As LongLong) As String
    Dim s As LongLong, i As LongLong, u As Long
    LocalNumber = StrTake(VarToStr(V, 0))
    s = StrPtr(LocalNumber)
    For i = 0 To Len(LocalNumber) - 1
        If MemInteger(s + i * 2) = 46 Then
            u = FirstOf(LC_POINT)
            If u > 32767 Then u = u - 65536
            MemInteger(s + i * 2) = u
            Exit For
        End If
    Next
    If MemInteger(s) = 45 Then
        u = FirstOf(LC_MINUS)
        If u > 32767 Then u = u - 65536
        If u <> 0 Then MemInteger(s) = u
    End If
End Function

' ---------------------------------------------------------------- dates

Private Sub TakeDate(W As Work, ByVal D As Double)
    DateSplit D, W.Day, W.Secs
    CalSplit W.Day, W.Y, W.M, W.D
    W.Hijri = CalendarNow() = 1
    ' the Buddhist years of the Thai locale
    If Not W.Hijri Then
        If NumberOf(LC_CALENDAR) = 7 Then W.Y = W.Y + 543
    End If
End Sub

Private Function Weekday0(W As Work) As Long
    Weekday0 = WeekdayOf(W.Day, 1) - 1
End Function

Private Sub PutMonth(W As Work, ByVal N As Long, ByVal Local As Boolean)
    If N < 3 Then
        PutWhole W, W.M, N
    ElseIf W.Hijri Then
        PutString W, HijriMonth(W.M)
    ElseIf N = 3 Then
        If Not Local Then Local = Not IsEastAsian(W)
        If Local Then PutShortMonth W, W.M Else PutString W, Left(EnglishMonth(W.M), 3)
    Else
        If Not Local Then Local = Not IsEastAsian(W)
        If Local Then PutFullMonth W, W.M Else PutString W, EnglishMonth(W.M)
    End If
End Sub

Private Sub PutYear(W As Work, ByVal N As Long)
    Dim top As Long
    If N = 2 And W.WideYear Then
        top = SysYearMax()
        If W.Y > top Or W.Y < top - 99 Then N = 4
    End If
    If N = 2 Then PutWhole W, W.Y Mod 100, 2 Else PutWhole W, W.Y, 4
End Sub

Private Sub PutHour12(W As Work, ByVal N As Long)
    PutWhole W, (W.Secs \ 3600 + 11) Mod 12 + 1, N
End Sub

Private Sub PutNoon(W As Work, ByVal N As Long)
    Dim after As Boolean
    after = W.Secs >= 43200
    Select Case N
    Case 1: If after Then PutString W, "PM" Else PutString W, "AM"
    Case 2: If after Then PutString W, "pm" Else PutString W, "am"
    Case 3: If after Then PutString W, "P" Else PutString W, "A"
    Case 4: If after Then PutString W, "p" Else PutString W, "a"
    Case Else: If after Then PutLocale W, LC_PM Else PutLocale W, LC_AM
    End Select
End Sub

' The date and time as the text at Picture, one of Windows' pictures, says: d, M, y, h, H, m, s, t, g and '...'; anything else as it is.
Private Sub PutPicture(W As Work, ByVal Picture As LongLong)
    Dim p As LongLong, last As LongLong, u As Long, n As Long, wide As Long
    p = Picture
    last = p + StrLenB(Picture) - 2
    Do While p <= last
        u = MemInteger(p)
        n = 1
        Do While p + n * 2 <= last
            If MemInteger(p + n * 2) <> u Then Exit Do
            n = n + 1
        Loop
        If n > 1 Then wide = 2 Else wide = 1
        Select Case u
        Case 39             ' '
            n = 1
            Do While p + n * 2 <= last
                If MemInteger(p + n * 2) = 39 Then
                    If p + n * 2 = last Then Exit Do
                    If MemInteger(p + n * 2 + 2) <> 39 Then Exit Do
                    n = n + 1
                End If
                PutChar W, MemInteger(p + n * 2)
                n = n + 1
            Loop
            n = n + 1
        Case 100            ' d
            If n > 4 Then n = 4
            If n < 3 Then
                PutWhole W, W.D, n
                W.DayShown = True
            Else
                PutLocale W, LocalDay(Weekday0(W), n = 3)
            End If
        Case 77: If n > 4 Then n = 4
            PutMonth W, n, True
        Case 121            ' y
            If n > 2 Then PutYear W, 4 Else PutYear W, 2
        Case 104: PutHour12 W, wide
        Case 72: PutWhole W, W.Secs \ 3600, wide
        Case 109: PutWhole W, (W.Secs \ 60) Mod 60, wide
        Case 115: PutWhole W, W.Secs Mod 60, wide
        Case 116            ' t
            If n > 1 Then
                PutNoon W, 5
            ElseIf W.Secs >= 43200 Then
                If FirstOf(LC_PM) <> 0 Then PutChar W, FirstOf(LC_PM)
            Else
                If FirstOf(LC_AM) <> 0 Then PutChar W, FirstOf(LC_AM)
            End If
        Case 103: PutEra W, 3
        Case Else: PutRun W, p, n
        End Select
        p = p + n * 2
    Loop
End Sub

' The Japanese era of the date, 0 when it is before all of them, and its first year.
Private Function JapaneseEra(W As Work, ByRef FirstYear As Long) As Long
    If W.Day >= 43586 Then              ' 2019-05-01
        JapaneseEra = 5: FirstYear = 2019
    ElseIf W.Day >= 32516 Then          ' 1989-01-08
        JapaneseEra = 4: FirstYear = 1989
    ElseIf W.Day >= 9856 Then           ' 1926-12-25
        JapaneseEra = 3: FirstYear = 1926
    ElseIf W.Day >= 4595 Then           ' 1912-07-30
        JapaneseEra = 2: FirstYear = 1912
    ElseIf W.Day >= -11642 Then         ' 1868-02-15
        JapaneseEra = 1: FirstYear = 1868
    End If
End Function

' g, gg and ggg: the name of the era.
Private Sub PutEra(W As Work, ByVal N As Long)
    Dim first As Long, s As String
    NeedLanguage W
    Select Case W.Lang
    Case LG_THAI: PutString W, "พ.ศ."
    Case LG_KOREAN: If N = 3 Then PutString W, "서기"
    Case LG_JAPANESE
        Select Case JapaneseEra(W, first)
        Case 1: s = "M明治"
        Case 2: s = "T大正"
        Case 3: s = "S昭和"
        Case 4: s = "H平成"
        Case 5: s = "R令和"
        Case Else: Exit Sub
        End Select
        If N = 1 Then PutString W, Left(s, 1) Else PutString W, Mid(s, 2, N - 1)
    End Select
End Sub

' e and ee: the year of the era.
Private Sub PutEraYear(W As Work, ByVal N As Long)
    Dim first As Long
    Select Case W.Lang
    Case LG_JAPANESE: If JapaneseEra(W, first) > 0 Then PutWhole W, W.Y - first + 1, N Else PutWhole W, W.Y, N
    Case LG_KOREAN: If N = 1 Then PutWhole W, (W.Y + 2333) Mod 100, 1 Else PutWhole W, W.Y + 2333, 1
    Case Else: PutWhole W, W.Y, 1
    End Select
End Sub

Private Sub PutGeneral(W As Work)
    If W.Day <> 0 Then
        W.WideYear = True
        PutPicture W, LocaleText(LC_SHORTDATE)
        W.WideYear = False
        If W.Secs = 0 Then Exit Sub
        PutChar W, 32
    End If
    PutPicture W, LocaleText(LC_TIMEFORMAT)
End Sub

' Writes the date of W with the first section of the format; the others are not for dates.
Private Sub WriteDate(W As Work)
    Dim i As Long, t As LongLong, n As Long
    For i = W.S(1).First To W.S(1).Last
        t = W.Toks + i * 16
        n = MemLong(t + 4)
        Select Case MemLong(t)
        Case TK_LITERAL: PutRun W, MemLongLong(t + 8), n
        Case TK_COLON: PutLocale W, LC_TIMESEP
        Case TK_SLASH: PutLocale W, LC_DATESEP
        Case TK_DAY
            Select Case n
            Case 1, 2: PutWhole W, W.D, n: W.DayShown = True
            Case 3, 4
                If IsEastAsian(W) Then
                    If n = 3 Then PutString W, Left(EnglishDay(Weekday0(W)), 3) Else PutString W, EnglishDay(Weekday0(W))
                Else
                    PutLocale W, LocalDay(Weekday0(W), n = 3)
                End If
            Case 5: PutPicture W, LocaleText(LC_SHORTDATE)
            Case Else: PutPicture W, LocaleText(LC_LONGDATE)
            End Select
        Case TK_MONTH: PutMonth W, n, False
        Case TK_YEAR
            If n = 1 Then PutWhole W, W.Day - CalNumber(YearOf(W), 1, 1) + 1, 1 Else PutYear W, n
        Case TK_HOUR: PutWhole W, W.Secs \ 3600, n
        Case TK_HOUR12: PutHour12 W, n
        Case TK_MINUTE: PutWhole W, (W.Secs \ 60) Mod 60, n
        Case TK_SECOND: PutWhole W, W.Secs Mod 60, n
        Case TK_NOON: PutNoon W, n
        Case TK_WEEK
            If n = 1 Then
                PutWhole W, WeekdayOf(W.Day, FirstDayUsed(W.FirstDay)), 1
            Else
                PutWhole W, WeekOfYear(W.Day, FirstDayUsed(W.FirstDay), FirstWeekUsed(W.FirstWeek)), 1
            End If
        Case TK_QUARTER: PutWhole W, (W.M + 2) \ 3, 1
        Case TK_CLOCK: PutPicture W, LocaleText(LC_TIMEFORMAT)
        Case TK_GENERAL: PutGeneral W
        Case TK_ERA: PutEra W, n
        Case TK_ERAYEAR: PutEraYear W, n
        Case TK_LOCALDAY: PutLocale W, LocalDay(Weekday0(W), n = 3)
        Case TK_LOCALMONTH: If n = 3 Then PutLocale W, LC_SHORTMONTH + W.M - 1 Else PutLocale W, LC_MONTH + W.M - 1
        End Select
    Next
End Sub

' The year in the thread's calendar (Y can be a Buddhist one).
Private Function YearOf(W As Work) As LongLong
    Dim y As LongLong, m As LongLong, d As LongLong
    CalSplit W.Day, y, m, d
    YearOf = y
End Function

' Medium Date: a picture for the language, as OLE has them; most have dd-MMM-yy.
Private Function MediumDate(W As Work) As String
    NeedLanguage W
    MediumDate = "dd-MMM-yy"
    Select Case W.Lang
    Case 25701: MediumDate = "dd. MMM. yy"                ' de
    Case 25459: MediumDate = "dd.MMM yyyy"                ' cs
    Case 28258, 28270, 28271: MediumDate = "dd.MM.yyyy"   ' nb, nn, no
    Case 29558: MediumDate = "dd/MM yyyy"                 ' sv
    Case 28788: If LocaleString(LC_NAME) <> "pt-PT" Then MediumDate = "dd/MMM/yy"      ' pt
    Case LG_JAPANESE: MediumDate = "yy-MM-dd"
    Case LG_CHINESE: If LocaleString(LC_NAME) = "zh-CN" Then MediumDate = "yy-MM-dd"
    Case LG_KOREAN: MediumDate = "yy년 M월 d일"
    End Select
End Function

' ---------------------------------------------------------------- texts

' Writes the N characters at P with the format's section for texts, its second one when there are none.
Private Sub PutText(W As Work, ByVal P As LongLong, ByVal N As LongLong)
    Dim k As Long, i As Long, t As LongLong, c As Long, places As LongLong, s As String
    k = 1
    If N = 0 Then
        If W.Sections < 2 Then Exit Sub
        k = 2
    End If
    With W.S(k)
        If .Lower <> .Upper And N > 0 Then
            s = StrRepeatUnit(N, 32)
            MemCopy StrPtr(s), P, N * 2
            If .Lower Then s = LCase(s) Else s = UCase(s)
            P = StrPtr(s)
        End If
        places = .Before
        If .FromLeft And N > places Then P = P + (N - places) * 2: N = places
        For i = .First To .Last
            t = W.Toks + i * 16
            c = MemLong(t + 4)
            Select Case MemLong(t)
            Case TK_LITERAL: PutRun W, MemLongLong(t + 8), c
            Case TK_AT, TK_AND
                Do While c > 0
                    If N > 0 And (N >= places Or .FromLeft) Then
                        PutChar W, MemInteger(P)
                        P = P + 2
                        N = N - 1
                    ElseIf MemLong(t) = TK_AT Then
                        PutChar W, 32
                    End If
                    places = places - 1
                    c = c - 1
                Loop
            End Select
        Next
        PutRun W, P, N
    End With
End Sub

' ---------------------------------------------------------------- Format

' Format of the Variant at V with the format text at F.
Public Function FormatText(ByVal V As LongLong, ByVal F As LongLong, ByVal FirstDay As Long, ByVal FirstWeek As Long) As String
    Dim b As Box, held As Variant, w As Work, n As LongLong, t As Long, s As String, d As Double
    If FirstDay < 0 Or FirstDay > 7 Or FirstWeek < 0 Or FirstWeek > 3 Then RaiseNumber 5
    V = VarPlain(VarSeen(V, VarPtr(b)), VarPtr(held))
    t = MemInteger(V)
    n = StrLenB(F) \ 2
    ' brackets alone are no format
    If n > 1 Then
        If MemInteger(F) = 91 Then If BracketsOnly(F, n) Then n = 0
    End If
    If n = 0 Then FormatText = PlainText(V): Exit Function
    If n >= 5 Then
        If NamedFormat(V, F, n, s) Then FormatText = s: Exit Function
    End If
    Start w, n + 2
    w.FirstDay = FirstDay
    w.FirstWeek = FirstWeek
    Scan w, F, n
    Select Case w.Kind
    Case KD_DATE
        If t = VT_EMPTY Or t = VT_NULL Then Exit Function
        If ToDate(V, d) Then
            TakeDate w, d
            WriteDate w
        Else
            FormatText = LocalText(V)
            Exit Function
        End If
    Case KD_TEXT
        If t <> VT_EMPTY And t <> VT_NULL Then s = LocalText(V)
        PutText w, StrPtr(s), Len(s)
    Case Else
        If t = VT_EMPTY Or t = VT_NULL Then
            If w.Sections < 4 Then Exit Function
            PutNumber w, 4
        ElseIf ValueDigits(w, V, s) Then
            PutNumber w, 0
        ElseIf s <> "" Then
            FormatText = s
            Exit Function
        ElseIf t = VT_STRING Then
            ' a text that is no number can be a date, or True or False
            If WordOrDate(w, V) Then
                PutNumber w, 0
            Else
                FormatText = LocalText(V)
                Exit Function
            End If
        Else
            FormatText = LocalText(V)
            Exit Function
        End If
    End Select
    FormatText = Taken(w)
End Function

Private Function BracketsOnly(ByVal F As LongLong, ByVal N As LongLong) As Boolean
    Dim i As LongLong
    For i = 1 To N - 1
        Select Case MemInteger(F + i * 2)
        Case 59: Exit Function
        Case 93: BracketsOnly = (i = N - 1): Exit Function
        End Select
    Next
End Function

' The digits of a text that is a date (its number) or True or False.
Private Function WordOrDate(W As Work, ByVal V As LongLong) As Boolean
    Dim s As LongLong, day As LongLong, secs As LongLong, b As Box, d As Double, odd As String
    s = MemLongLong(V + 8)
    If DateRead(s, day, secs) Then
        d = DateMake(day, secs)
        b.Word = VT_DOUBLE
        b.Value = MemLongLong(VarPtr(d))
        WordOrDate = ValueDigits(W, VarPtr(b), odd)
        Exit Function
    End If
    Select Case BooleanWord(s)
    Case 1: WholeDigits W, -1, 0: WordOrDate = True
    Case 2: WholeDigits W, 0, 0: WordOrDate = True
    End Select
End Function

' The value as a date; False when it is a text that is none.
Private Function ToDate(ByVal V As LongLong, ByRef D As Double) As Boolean
    Dim day As LongLong, secs As LongLong, w As Work, e As ErrBox, n As LongLong
    If MemInteger(V) <> VT_STRING Then
        D = VarToDouble(V, False, 0)
        If Not DateInRange(D) Then RaiseNumber 6
        ToDate = True
        Exit Function
    End If
    If DateRead(MemLongLong(V + 8), day, secs) Then
        D = DateMake(day, secs)
        ToDate = True
        Exit Function
    End If
    If TextNumber(MemLongLong(V + 8), D) Then
        If Not DateInRange(D) Then RaiseNumber 6
        ToDate = True
    End If
End Function

' The number in the text at S as a Double, with a % after it or as True or False too.
Private Function TextNumber(ByVal S As LongLong, ByRef D As Double) As Boolean
    Dim w As Work, r As LongLong
    Start w, 0
    If TextDigits(w, S) Then
        If w.N > 0 Then
            r = DigitsToDouble(w.Digs, w.N, w.E, False)
            If r < 0 Then RaiseNumber 6
            If w.Neg Then r = r Or (-9223372036854775807^ - 1)
            MemLongLong(VarPtr(D)) = r
        End If
        TextNumber = True
    Else
        Select Case BooleanWord(S)
        Case 1: D = -1: TextNumber = True
        Case 2: TextNumber = True
        End Select
    End If
End Function

' The value as text for @ and &: numbers with the user's own point, dates as General Date.
Private Function LocalText(ByVal V As LongLong) As String
    Select Case MemInteger(V)
    Case VT_STRING: MemLongLong(VarPtr(LocalText)) = StrCopy(MemLongLong(V + 8))
    Case VT_DATE: LocalText = DateText(V, "", 0, 0)
    Case VT_SINGLE, VT_DOUBLE, VT_CURRENCY, VT_DECIMAL, VT_INTEGER, VT_LONG, VT_LONGLONG, VT_LONG128: LocalText = LocalNumber(V)
    Case Else: LocalText = StrTake(VarToStr(V, 0))
    End Select
End Function

' The Variant at V, a date, with a picture; "" is General Date.
Private Function DateText(ByVal V As LongLong, ByVal Picture As String, ByVal FirstDay As Long, ByVal FirstWeek As Long) As String
    Dim w As Work, d As Double
    Start w, 0
    MemLongLong(VarPtr(d)) = MemLongLong(V + 8)
    TakeDate w, d
    If Picture = "" Then PutGeneral w Else PutPicture w, StrPtr(Picture)
    DateText = Taken(w)
End Function

' Format without a format: a text that is a number, a date or True or False is taken for that.
Private Function PlainText(ByVal V As LongLong) As String
    Dim b As Box, day As LongLong, secs As LongLong, d As Double
    Select Case MemInteger(V)
    Case VT_EMPTY, VT_NULL
    Case VT_STRING
        If NumberBox(MemLongLong(V + 8), b) Then
            PlainText = LocalNumber(VarPtr(b))
        ElseIf DateRead(MemLongLong(V + 8), day, secs) Then
            d = DateMake(day, secs)
            b.Word = VT_DATE
            b.Value = MemLongLong(VarPtr(d))
            PlainText = LocalText(VarPtr(b))
        Else
            Select Case BooleanWord(MemLongLong(V + 8))
            Case 1: PlainText = "True"
            Case 2: PlainText = "False"
            Case Else: PlainText = LocalText(V)
            End Select
        End If
    Case Else: PlainText = LocalText(V)
    End Select
End Function

' The number in a text as a Decimal, or a Double when it has no place in one.
Private Function NumberBox(ByVal S As LongLong, B As Box) As Boolean
    Dim w As Work, m As Decimal, d As Double, k As LongLong
    Start w, 0
    If Not TextDigits(w, S) Then Exit Function
    NumberBox = True
    If w.N + w.E <= 28 And w.E >= -28 And w.N <= 28 Then
        For k = 0 To w.N - 1
            m = m * 10 + MemByte(w.Digs + k)
        Next
        For k = 1 To w.E
            m = m * 10
        Next
        For k = 1 To -w.E
            m = m / 10
        Next
        If w.Neg Then m = -m
        PutDecimal VarPtr(B), m
    Else
        If Not TextNumber(S, d) Then Exit Function
        PutDouble VarPtr(B), d
    End If
End Function

' The formats with names. False when F is none of them.
Private Function NamedFormat(ByVal V As LongLong, ByVal F As LongLong, ByVal N As LongLong, ByRef Result As String) As Boolean
    Dim last As LongLong, s As String, w As Work, t As Long
    last = F + N * 2 - 2
    t = MemInteger(V)
    Select Case MemInteger(F) Or 32
    Case 103            ' g
        If N = 14 Then If GoesOn(F, last, "general number") Then NamedFormat = True: Result = GeneralNumber(V): Exit Function
        If N = 12 Then If GoesOn(F, last, "general date") Then s = "c"
    Case 108            ' l
        If N = 9 Then If GoesOn(F, last, "long time") Then s = "ttttt" Else If GoesOn(F, last, "long date") Then s = "dddddd"
    Case 109            ' m
        If N = 11 Then
            If GoesOn(F, last, "medium time") Then
                If NumberOf(LC_NOONFIRST) = 1 Then s = "AMPM hh:nn" Else s = "hh:nn AMPM"
            ElseIf GoesOn(F, last, "medium date") Then
                NamedFormat = True
                Result = MediumText(V)
                Exit Function
            End If
        End If
    Case 115            ' s
        If N = 10 Then
            If GoesOn(F, last, "short time") Then
                s = "hh:nn"
            ElseIf GoesOn(F, last, "short date") Then
                s = "ddddd"
            ElseIf GoesOn(F, last, "scientific") Then
                s = "0.00E+00"
            End If
        ElseIf N = 8 Then
            If GoesOn(F, last, "standard") Then s = "#,##0.00"
        End If
    Case 102: If N = 5 Then If GoesOn(F, last, "fixed") Then s = "0.00"
    Case 112: If N = 7 Then If GoesOn(F, last, "percent") Then s = "0.00%"
    Case 99
        If N = 8 Then
            If GoesOn(F, last, "currency") Then NamedFormat = True: Result = FormatLayout(V, -1, -1, -2, -1, STYLE_FORMAT): Exit Function
        End If
    Case 116: If N = 10 Then If GoesOn(F, last, "true/false") Then s = "True;True;False"
    Case 121: If N = 6 Then If GoesOn(F, last, "yes/no") Then s = "Yes;Yes;No"
    Case 111: If N = 6 Then If GoesOn(F, last, "on/off") Then s = "On;On;Off"
    End Select
    If s = "" Then Exit Function
    NamedFormat = True
    If N <= 10 And InStr(1, s, ";") > 0 Then Result = WordPair(V, s) Else Result = FormatText(V, StrPtr(s), 0, 0)
End Function

' Pair: "word for not 0;the same;word for 0".
Private Function WordPair(ByVal V As LongLong, Pair As String) As String
    Dim w As Work, odd As String, p() As String
    If MemInteger(V) = VT_EMPTY Or MemInteger(V) = VT_NULL Then Exit Function
    Start w, 0
    If Not ValueDigits(w, V, odd) Then
        If odd <> "" Then WordPair = odd: Exit Function
        If MemInteger(V) <> VT_STRING Then WordPair = LocalText(V): Exit Function
        If Not WordOrDate(w, V) Then WordPair = LocalText(V): Exit Function
    End If
    p = Split(Pair, ";")
    If w.N > 0 Then WordPair = p(0) Else WordPair = p(2)
End Function

Private Function GeneralNumber(ByVal V As LongLong) As String
    Dim b As Box, d As Double
    Select Case MemInteger(V)
    Case VT_EMPTY, VT_NULL: Exit Function
    Case VT_STRING
        If NumberBox(MemLongLong(V + 8), b) Then
            V = VarPtr(b)
        ElseIf ToDate(V, d) Then
            PutDouble VarPtr(b), d
            V = VarPtr(b)
        Else
            GeneralNumber = LocalText(V)
            Exit Function
        End If
    Case VT_DATE, VT_BOOLEAN
        PutDouble VarPtr(b), VarToDouble(V, False, 0)
        V = VarPtr(b)
    End Select
    GeneralNumber = LocalText(V)
End Function

Private Function MediumText(ByVal V As LongLong) As String
    Dim b As Box, d As Double, w As Work
    If MemInteger(V) = VT_EMPTY Or MemInteger(V) = VT_NULL Then Exit Function
    If Not ToDate(V, d) Then MediumText = LocalText(V): Exit Function
    PutDate VarPtr(b), d
    MediumText = DateText(VarPtr(b), MediumDate(w), 0, 0)
End Function

' ---------------------------------------------------------------- FormatNumber and its kin

' A yes or no of FormatNumber: -2 is the user's own.
Private Function Choice(ByVal Given As Long, ByVal Own As Boolean) As Boolean
    Select Case Given
    Case -2: Choice = Own
    Case -1: Choice = True
    Case 0
    Case Else: RaiseNumber 5
    End Select
End Function

' The order of the parts: n the number, $ the symbol, - the minus, ( ) and blanks as they are.
Private Function PositiveOrder(ByVal Pattern As Long) As String
    Select Case Pattern
    Case 1: PositiveOrder = "n$"
    Case 2: PositiveOrder = "$ n"
    Case 3: PositiveOrder = "n $"
    Case Else: PositiveOrder = "$n"
    End Select
End Function

Private Function NegativeOrder(ByVal Pattern As Long) As String
    Select Case Pattern
    Case 0: NegativeOrder = "($n)"
    Case 2: NegativeOrder = "$-n"
    Case 3: NegativeOrder = "$n-"
    Case 4: NegativeOrder = "(n$)"
    Case 5: NegativeOrder = "-n$"
    Case 6: NegativeOrder = "n-$"
    Case 7: NegativeOrder = "n$-"
    Case 8: NegativeOrder = "-n $"
    Case 9: NegativeOrder = "-$ n"
    Case 10: NegativeOrder = "n $-"
    Case 11: NegativeOrder = "$ n-"
    Case 12: NegativeOrder = "$ -n"
    Case 13: NegativeOrder = "n- $"
    Case 14: NegativeOrder = "($ n)"
    Case 15: NegativeOrder = "(n $)"
    Case Else: NegativeOrder = "-$n"
    End Select
End Function

Private Function NumberOrder(ByVal Pattern As Long) As String
    Select Case Pattern
    Case 0: NumberOrder = "(n)"
    Case 2: NumberOrder = "- n"
    Case 3: NumberOrder = "n-"
    Case 4: NumberOrder = "n -"
    Case Else: NumberOrder = "-n"
    End Select
End Function

' The order S with parentheses, or without them (then the minus goes where Other, the order of the other kind of number, has it).
Private Function WithParens(S As String, ByVal Parens As Boolean, Other As String) As String
    If Parens Then
        If Left(S, 1) = "(" Then WithParens = S Else WithParens = "(" & Trim(Replace(S, "-", "")) & ")"
    ElseIf Left(S, 1) <> "(" Then
        WithParens = S
    Else
        WithParens = Mid(S, 2, Len(S) - 2)
        If Right(Other, 2) = " -" Then
            WithParens = WithParens & " -"
        ElseIf Right(Other, 1) = "-" Then
            WithParens = WithParens & "-"
        ElseIf Left(Other, 2) = "- " Then
            WithParens = "- " & WithParens
        Else
            WithParens = "-" & WithParens
        End If
    End If
End Function

' FormatNumber (Style 1), FormatCurrency (2), FormatPercent (3) and the format Currency (0) of the Variant at V.
Public Function FormatLayout(ByVal V As LongLong, ByVal Digits As Long, ByVal Lead As Long, ByVal Parens As Long, _
    ByVal Group As Long, ByVal Style As Long) As String
    Dim b As Box, held As Variant, w As Work, money As Boolean, t As Long, odd As String, positive As String, negative As String
    Dim other As String, zero As Boolean, wrap As Boolean, grouped As Boolean, d As Double
    money = Style = STYLE_CURRENCY Or Style = STYLE_FORMAT
    If Digits < -1 Then RaiseNumber 5
    If money Then
        positive = PositiveOrder(NumberOf(LC_CURRENCY))
        negative = NegativeOrder(NumberOf(LC_NEGCURRENCY))
        If Digits = -1 Then Digits = NumberOf(LC_MONDIGITS)
        If Left(negative, 1) = "(" Then other = NumberOrder(NumberOf(LC_NEGNUMBER))
    Else
        positive = "n"
        negative = NumberOrder(NumberOf(LC_NEGNUMBER))
        If Digits = -1 Then Digits = NumberOf(LC_DIGITS)
        If Left(negative, 1) = "(" Then other = NegativeOrder(NumberOf(LC_NEGCURRENCY))
    End If
    zero = Choice(Lead, NumberOf(LC_LEADZERO) <> 0)
    wrap = Choice(Parens, Left(negative, 1) = "(")
    grouped = Choice(Group, True)
    V = VarPlain(VarSeen(V, VarPtr(b)), VarPtr(held))
    t = MemInteger(V)
    If t = VT_EMPTY Or t = VT_NULL Then Exit Function
    Start w, 24
    If Not ValueDigits(w, V, odd) Then
        If odd <> "" Then FormatLayout = odd: Exit Function
        If t <> VT_STRING Then RaiseNumber 13
        If Not WordOrDate(w, V) Then
            If Style <> STYLE_FORMAT Then RaiseNumber 13
            FormatLayout = LocalText(V)
            Exit Function
        End If
    End If
    If Style = 3 Then w.Style = STYLE_NUMBER Else w.Style = Style
    AddOrder w, positive, Digits, zero, grouped, Style = 3
    If w.Neg Then AddOrder w, WithParens(negative, wrap, other), Digits, zero, grouped, Style = 3
    PutNumber w, 0
    FormatLayout = Taken(w)
End Function

' Adds a section that writes the parts of a number in this order.
Private Sub AddOrder(W As Work, Order As String, ByVal Digits As Long, ByVal Zero As Boolean, ByVal Grouped As Boolean, ByVal Percent As Boolean)
    Dim i As LongLong, u As Long
    OpenSection W
    With W.S(W.Sections)
        .Grouped = Grouped
        For i = 0 To Len(Order) - 1
            u = MemInteger(StrPtr(Order) + i * 2)
            Select Case u
            Case 110
                If Zero Then AddToken W, TK_ZEROS, 1, 0 Else AddToken W, TK_HASHES, 1, 0
                .Before = 1
                If Digits > 0 Then
                    AddToken W, TK_POINT, 0, 0
                    AddToken W, TK_ZEROS, Digits, 0
                    .After = Digits
                End If
                If Percent Then AddToken W, TK_CHAR, 37, 0: .Percents = 1
            Case 36: AddToken W, TK_SYMBOL, 0, 0
            Case 45: AddToken W, TK_MINUS, 0, 0
            Case Else: AddToken W, TK_CHAR, u, 0
            End Select
        Next
        .Last = W.Count - 1
    End With
End Sub

' ---------------------------------------------------------------- FormatDateTime, MonthName, WeekdayName

Public Function FormatMoment(ByVal V As LongLong, ByVal Which As Long) As String
    Dim b As Box, held As Variant, x As Box, d As Double, s As String
    Select Case Which
    Case 0
    Case 1: s = LocaleString(LC_LONGDATE)
    Case 2: s = LocaleString(LC_SHORTDATE)
    Case 3: s = LocaleString(LC_TIMEFORMAT)
    Case 4: s = "HH'" & LocaleString(LC_TIMESEP) & "'mm"
    Case Else: RaiseNumber 5
    End Select
    V = VarPlain(VarSeen(V, VarPtr(b)), VarPtr(held))
    If MemInteger(V) = VT_NULL Then Exit Function
    If Not ToDate(V, d) Then RaiseNumber 13
    PutDate VarPtr(x), d
    FormatMoment = DateText(VarPtr(x), s, 0, 0)
End Function

Public Function NameOfMonth(ByVal M As Long, ByVal Short As Boolean) As String
    Dim w As Work
    If M < 1 Or M > 12 Then RaiseNumber 5
    If CalendarNow() = 1 Then
        NameOfMonth = HijriMonth(M)
    ElseIf Short Then
        Start w, 0
        PutShortMonth w, M
        NameOfMonth = Taken(w)
    Else
        NameOfMonth = LocaleString(LC_MONTH + M - 1)
    End If
End Function

Public Function NameOfWeekday(ByVal N As Long, ByVal Short As Boolean, ByVal FirstDay As Long) As String
    If N < 1 Or N > 7 Then RaiseNumber 5
    NameOfWeekday = LocaleString(LocalDay((N - 2 + FirstDayUsed(FirstDay)) Mod 7, Short))
End Function
