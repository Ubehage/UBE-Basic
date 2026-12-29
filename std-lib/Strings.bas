Attribute VB_Name = "Strings"
' VB6's Strings module (vb6-lang/10-strings.md): pieces, characters, case, search, Split and Join.
' Lengths, starts and positions are LongLong. A String argument is taken ByRef so that a call does not
' copy the whole string (a value that is not a variable is copied into a temporary by the caller, as
' for any ByRef argument); these functions never change their arguments. A Compare
' argument that is left out is what the program's module says (Option Compare): the compiler gives 1 for Text, and for
' Binary (or 0) it calls the function of the same name + Binary in Searches.bas.
' (With a Variant the forms without $ give a Variant, Null for Null: CodeGen.VariantForm.)
Option Explicit

Public Enum VbTriState
    vbUseDefault = -2
    vbTrue = -1
    vbFalse = 0
End Enum

Public Enum VbDateTimeFormat
    vbGeneralDate
    vbLongDate
    vbShortDate
    vbLongTime
    vbShortTime
End Enum

Public Enum VbCompareMethod
    vbBinaryCompare
    vbTextCompare
    vbDatabaseCompare
End Enum

' What StrConv does; values may be added up.
Public Enum VbStrConv
    vbUpperCase = 1
    vbLowerCase = 2
    vbProperCase = 3
    vbWide = 4
    vbNarrow = 8
    vbKatakana = 16
    vbHiragana = 32
    vbUnicode = 64
    vbFromUnicode = 128
End Enum

Private Const MAXLL As LongLong = 9223372036854775807^
' The characters 128 to 159 of Windows-1252; the rest are the Unicode ones.
Private Const CLASSIC As String = "€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ"


' ---------------------------------------------------------------- lengths and pieces

' The number of characters (UTF-16 units; an odd last byte is not counted). The compiler works Len and
' LenB out itself (also of numbers and user-defined types); these are what it does for a String.
Public Function Len(Expression As String) As LongLong
Attribute Len.UBE_NamedArgs = False
    Len = StrLenB(StrPtr(Expression)) \ 2
End Function

' The number of bytes.
Public Function LenB(Expression As String) As LongLong
Attribute LenB.UBE_NamedArgs = False
    LenB = StrLenB(StrPtr(Expression))
End Function

' Count units of the string at S from unit First, as a new String.
Private Function Piece(ByVal S As LongLong, ByVal First As LongLong, ByVal Count As LongLong) As String
    Dim r As LongLong
    r = StrAlloc(Count * 2)
    If Count > 0 Then MemCopy r, S + First * 2, Count * 2
    Piece = StrTake(r)
End Function

Public Function Left(Text As String, ByVal Length As LongLong) As String
Attribute Left.UBE_ArgNames = "String Length"
    Dim s As LongLong, n As LongLong
    If Length < 0 Then RaiseNumber 5
    s = StrPtr(Text)
    n = StrLenB(s) \ 2
    If Length > n Then Length = n
    Left = Piece(s, 0, Length)
End Function

Public Function Right(Text As String, ByVal Length As LongLong) As String
Attribute Right.UBE_ArgNames = "String Length"
    Dim s As LongLong, n As LongLong
    If Length < 0 Then RaiseNumber 5
    s = StrPtr(Text)
    n = StrLenB(s) \ 2
    If Length > n Then Length = n
    Right = Piece(s, n - Length, Length)
End Function

' Mid(Text, Start[, Length]): a missing Length is the rest (the largest length is cut to the rest).
Public Function Mid(Text As String, ByVal Start As LongLong, Optional ByVal Length As LongLong = MAXLL) As String
Attribute Mid.UBE_ArgNames = "String Start Length"
    Dim s As LongLong, n As LongLong
    If Start < 1 Then RaiseNumber 5
    If Length < 0 Then RaiseNumber 5
    s = StrPtr(Text)
    n = StrLenB(s) \ 2
    If Start > n Then Mid = Piece(s, 0, 0): Exit Function
    If Length > n - Start + 1 Then Length = n - Start + 1
    Mid = Piece(s, Start - 1, Length)
End Function

' The same in bytes: a string may get an odd number of them.
Private Function BytePiece(ByVal S As LongLong, ByVal First As LongLong, ByVal Count As LongLong) As String
    Dim r As LongLong
    r = StrAlloc(Count)
    If Count > 0 Then MemCopy r, S + First, Count
    BytePiece = StrTake(r)
End Function

Public Function LeftB(Text As String, ByVal Length As LongLong) As String
Attribute LeftB.UBE_ArgNames = "String Length"
    Dim n As LongLong
    If Length < 0 Then RaiseNumber 5
    n = StrLenB(StrPtr(Text))
    If Length > n Then Length = n
    LeftB = BytePiece(StrPtr(Text), 0, Length)
End Function

Public Function RightB(Text As String, ByVal Length As LongLong) As String
Attribute RightB.UBE_ArgNames = "String Length"
    Dim n As LongLong
    If Length < 0 Then RaiseNumber 5
    n = StrLenB(StrPtr(Text))
    If Length > n Then Length = n
    RightB = BytePiece(StrPtr(Text), n - Length, Length)
End Function

Public Function MidB(Text As String, ByVal Start As LongLong, Optional ByVal Length As LongLong = MAXLL) As String
Attribute MidB.UBE_ArgNames = "String Start Length"
    Dim n As LongLong
    If Start < 1 Then RaiseNumber 5
    If Length < 0 Then RaiseNumber 5
    n = StrLenB(StrPtr(Text))
    If Start > n Then MidB = BytePiece(0, 0, 0): Exit Function
    If Length > n - Start + 1 Then Length = n - Start + 1
    MidB = BytePiece(StrPtr(Text), Start - 1, Length)
End Function

' Only U+0020 and U+3000 are trimmed (as VB6).
Private Function IsTrimmed(ByVal Unit As Long) As Boolean
    IsTrimmed = (Unit = 32 Or Unit = &H3000&)
End Function

Private Function UnitAt(ByVal S As LongLong, ByVal K As LongLong) As Long
    UnitAt = MemInteger(S + K * 2) And &HFFFF&
End Function

Public Function LTrim(Text As String) As String
Attribute LTrim.UBE_ArgNames = "String"
    Dim s As LongLong, n As LongLong, a As LongLong
    s = StrPtr(Text)
    n = StrLenB(s) \ 2
    Do While a < n
        If Not IsTrimmed(UnitAt(s, a)) Then Exit Do
        a = a + 1
    Loop
    LTrim = Piece(s, a, n - a)
End Function

Public Function RTrim(Text As String) As String
Attribute RTrim.UBE_ArgNames = "String"
    Dim s As LongLong, n As LongLong
    s = StrPtr(Text)
    n = StrLenB(s) \ 2
    Do While n > 0
        If Not IsTrimmed(UnitAt(s, n - 1)) Then Exit Do
        n = n - 1
    Loop
    RTrim = Piece(s, 0, n)
End Function

Public Function Trim(Text As String) As String
Attribute Trim.UBE_ArgNames = "String"
    Dim s As LongLong, n As LongLong, a As LongLong
    s = StrPtr(Text)
    n = StrLenB(s) \ 2
    Do While n > 0
        If Not IsTrimmed(UnitAt(s, n - 1)) Then Exit Do
        n = n - 1
    Loop
    Do While a < n
        If Not IsTrimmed(UnitAt(s, a)) Then Exit Do
        a = a + 1
    Loop
    Trim = Piece(s, a, n - a)
End Function

Public Function Space(ByVal Number As LongLong) As String
    Space = StrRepeatUnit(Number, 32)
End Function

' String(Number, Character): Number copies of the first character of Character. (The compiler calls
' Runtime itself, so that Character may also be a character code, as Chr takes.)
Public Function String(ByVal Number As LongLong, Character As String) As String
    String = StrRepeatFirst(Number, StrPtr(Character))
End Function

Public Function StrReverse(Expression As String) As String
    Dim s As LongLong, n As LongLong, r As LongLong, k As LongLong
    s = StrPtr(Expression)
    If s = 0 Then Exit Function
    n = StrLenB(s) \ 2
    r = StrAlloc(n * 2)
    For k = 0 To n - 1
        MemInteger(r + k * 2) = MemInteger(s + (n - 1 - k) * 2)
    Next
    StrReverse = StrTake(r)
End Function

' ---------------------------------------------------------------- characters

' The character with the Unicode code CharCode, 0 to 65535 (the same on every PC; ChrA gives the
' classic table).
Public Function Chr(ByVal CharCode As Long) As String
    If CharCode < 0 Or CharCode > 65535 Then RaiseNumber 5
    Chr = StrRepeatUnit(1, CharCode)
End Function

' -32768 to 65535 give one unit (the low 16 bits); &H10000 to &H10FFFF the surrogate pair of that code.
Public Function ChrW(ByVal CharCode As Long) As String
    Dim r As LongLong, c As Long
    If CharCode >= -32768 And CharCode <= 65535 Then
        ChrW = StrRepeatUnit(1, CharCode And &HFFFF&)
    ElseIf CharCode >= &H10000 And CharCode <= &H10FFFF Then
        c = CharCode - &H10000
        r = StrAlloc(4)
        PutUnit r, &HD800& + c \ 1024
        PutUnit r + 2, &HDC00& + (c And 1023)
        ChrW = StrTake(r)
    Else
        RaiseNumber 5
    End If
End Function

' The code of the first character, 0 to 65535 (Unicode, the same on every PC).
Public Function Asc(Text As String) As Long
Attribute Asc.UBE_ArgNames = "String"
    Dim s As LongLong
    s = StrPtr(Text)
    If StrLenB(s) < 2 Then RaiseNumber 5
    Asc = UnitAt(s, 0)
End Function

' The first UTF-16 unit, 0 to 65535.
Public Function AscW(Text As String) As Long
Attribute AscW.UBE_ArgNames = "String"
    Dim s As LongLong
    s = StrPtr(Text)
    If StrLenB(s) < 2 Then RaiseNumber 5
    AscW = UnitAt(s, 0)
End Function

' The classic table, Windows-1252 on every PC: ChrA(128) is the euro sign.
Public Function ChrA(ByVal CharCode As Long) As String
    If CharCode < 0 Or CharCode > 255 Then RaiseNumber 5
    If CharCode >= 128 And CharCode <= 159 Then ChrA = Mid(CLASSIC, CharCode - 127, 1) Else ChrA = StrRepeatUnit(1, CharCode)
End Function

' The code of the first character in the classic table; 63 ("?") for one that is not in it.
Public Function AscA(Text As String) As Long
Attribute AscA.UBE_ArgNames = "String"
    Dim c As Long
    c = Asc(Text)
    If c >= 128 And (c < 160 Or c > 255) Then
        c = InStr(1, CLASSIC, ChrW(c), vbBinaryCompare) + 127
        If c = 127 Then c = 63
    End If
    AscA = c
End Function

' A string of one byte.
Public Function ChrB(ByVal CharCode As Byte) As String
    Dim r As LongLong
    r = StrAlloc(1)
    MemByte(r) = CharCode
    ChrB = StrTake(r)
End Function

' The first byte.
Public Function AscB(Text As String) As Byte
Attribute AscB.UBE_ArgNames = "String"
    If StrLenB(StrPtr(Text)) = 0 Then RaiseNumber 5
    AscB = MemByte(StrPtr(Text))
End Function

' Stores a unit (0 to 65535) at an address.
Private Sub PutUnit(ByVal Address As LongLong, ByVal Unit As Long)
    If Unit > 32767 Then MemInteger(Address) = Unit - 65536 Else MemInteger(Address) = Unit
End Sub

' ---------------------------------------------------------------- search

' InStr(Start, String1, String2[, Compare]): the position of String2 in String1 from Start, 0 when it is not there.
' (InStr(String1, String2) is StrInStr2.)
Public Function InStr(ByVal Start As LongLong, String1 As String, String2 As String, Optional ByVal Compare As VbCompareMethod) As LongLong
Attribute InStr.UBE_NamedArgs = False
    InStr = PlaceOf(Start, StrPtr(String1), StrPtr(String2), Compare)
End Function

' The same in bytes, always binary (a fourth argument means nothing, as in VB6): the position may be odd or even.
' (InStrB(String1, String2) is Runtime.StrInStrB2.)
Public Function InStrB(ByVal Start As LongLong, String1 As String, String2 As String, Optional ByVal Unused As Long) As LongLong
Attribute InStrB.UBE_NamedArgs = False
    Dim s As LongLong, f As LongLong, n As LongLong, k As LongLong, i As LongLong, first As Byte
    If Start < 1 Then RaiseNumber 5
    s = StrPtr(String1)
    f = StrPtr(String2)
    n = StrLenB(s)
    k = StrLenB(f)
    If Start > n Then Exit Function
    If k = 0 Then InStrB = Start: Exit Function
    first = MemByte(f)
    For Start = Start To n - k + 1
        If MemByte(s + Start - 1) = first Then
            For i = 1 To k - 1
                If MemByte(s + Start - 1 + i) <> MemByte(f + i) Then Exit For
            Next
            If i = k Then InStrB = Start: Exit Function
        End If
    Next
End Function

' InStrRev(StringCheck, StringMatch[, Start[, Compare]]): the last position of StringMatch that lies within the
' first Start characters (-1: all of them), 0 when there is none.
Public Function InStrRev(StringCheck As String, StringMatch As String, Optional ByVal Start As LongLong = -1, _
    Optional ByVal Compare As VbCompareMethod) As LongLong
    Dim t As LongLong
    If Compare <> 0 Then t = SearchTable(Compare, True)
    InStrRev = LastPlace(t, StrPtr(StringCheck), StrPtr(StringMatch), Start)
End Function

' Replace(Expression, Find, ReplaceWith[, Start[, Count[, Compare]]]): the text from Start on, with at most Count
' (-1: every) occurrence of Find replaced, left to right. Start past the end + 1 gives vbNullString.
Public Function Replace(Expression As String, Find As String, ReplaceWith As String, Optional ByVal Start As LongLong = 1, _
    Optional ByVal Count As LongLong = -1, Optional ByVal Compare As VbCompareMethod) As String
Attribute Replace.UBE_ArgNames = "Expression Find Replace Start Count Compare"
    Dim t As LongLong
    If Compare <> 0 Then t = SearchTable(Compare, True)
    Replace = Replaced(t, StrPtr(Expression), StrPtr(Find), StrPtr(ReplaceWith), Start, Count)
End Function

' Split(Expression[, Delimiter[, Limit[, Compare]]]): the pieces between the delimiters, lower bound 0. An empty
' delimiter gives the whole expression as one piece; an empty expression or Limit 0 an empty array.
Public Function Split(Expression As String, Optional Delimiter As String = " ", Optional ByVal Limit As LongLong = -1, _
    Optional ByVal Compare As VbCompareMethod) As String()
    Dim t As LongLong
    If Compare <> 0 Then t = SearchTable(Compare, True)
    Split = Pieces(t, StrPtr(Expression), StrPtr(Delimiter), Limit)
End Function

' Filter(SourceArray, Match[, Include[, Compare]]): the elements with Match in them, or (Include False) those without it. An
' empty Match is in all of them. (Any array but a String() goes to VariantFns.FilterAny.)
Public Function Filter(SourceArray() As String, Match As String, Optional ByVal Include As Boolean = True, _
    Optional ByVal Compare As VbCompareMethod) As String()
    Dim t As LongLong
    If Compare <> 0 Then t = SearchTable(Compare, False)
    Filter = Filtered(MemLongLong(VarPtr(SourceArray)), StrPtr(Match), Include, t)
End Function

' -1, 0 or 1: String1 is less than, equal to or greater than String2. Compare 0: unit by unit; 1: in the order of the user's
' language, without case; else the LCID of the language.
Public Function StrComp(String1 As String, String2 As String, Optional ByVal Compare As VbCompareMethod) As Integer
    StrComp = TextCompareBy(StrPtr(String1), StrPtr(String2), Compare)
End Function

' Join(SourceArray[, Delimiter]): the elements with Delimiter between them. No array or no elements:
' vbNullString; more than one dimension: error 5.
Public Function Join(SourceArray() As String, Optional Delimiter As String = " ") As String
    Join = JoinStrings(MemLongLong(VarPtr(SourceArray)), StrPtr(Delimiter))
End Function

' ---------------------------------------------------------------- formats (the engine is Formats.bas)

' The value as the format says, by the user's locale; Null and Empty are "" unless the format has a fourth section.
Public Function Format(Expression As Variant, Optional Fmt As String, Optional ByVal FirstDayOfWeek As VbDayOfWeek = vbSunday, _
    Optional ByVal FirstWeekOfYear As VbFirstWeekOfYear = vbFirstJan1) As String
Attribute Format.UBE_ArgNames = "Expression Format FirstDayOfWeek FirstWeekOfYear"
    Format = FormatText(VarPtr(Expression), StrPtr(Fmt), FirstDayOfWeek, FirstWeekOfYear)
End Function

' A number with the digits, minus and groups of the user's locale. -1 digits and vbUseDefault are the locale's own.
Public Function FormatNumber(Expression As Variant, Optional ByVal NumDigitsAfterDecimal As Long = -1, _
    Optional ByVal IncludeLeadingDigit As VbTriState = vbUseDefault, Optional ByVal UseParensForNegativeNumbers As VbTriState = vbUseDefault, _
    Optional ByVal GroupDigits As VbTriState = vbUseDefault) As String
    FormatNumber = FormatLayout(VarPtr(Expression), NumDigitsAfterDecimal, IncludeLeadingDigit, UseParensForNegativeNumbers, GroupDigits, 1)
End Function

Public Function FormatCurrency(Expression As Variant, Optional ByVal NumDigitsAfterDecimal As Long = -1, _
    Optional ByVal IncludeLeadingDigit As VbTriState = vbUseDefault, Optional ByVal UseParensForNegativeNumbers As VbTriState = vbUseDefault, _
    Optional ByVal GroupDigits As VbTriState = vbUseDefault) As String
    FormatCurrency = FormatLayout(VarPtr(Expression), NumDigitsAfterDecimal, IncludeLeadingDigit, UseParensForNegativeNumbers, GroupDigits, 2)
End Function

Public Function FormatPercent(Expression As Variant, Optional ByVal NumDigitsAfterDecimal As Long = -1, _
    Optional ByVal IncludeLeadingDigit As VbTriState = vbUseDefault, Optional ByVal UseParensForNegativeNumbers As VbTriState = vbUseDefault, _
    Optional ByVal GroupDigits As VbTriState = vbUseDefault) As String
    FormatPercent = FormatLayout(VarPtr(Expression), NumDigitsAfterDecimal, IncludeLeadingDigit, UseParensForNegativeNumbers, GroupDigits, 3)
End Function

Public Function FormatDateTime(Expression As Variant, Optional ByVal NamedFormat As VbDateTimeFormat = vbGeneralDate) As String
    FormatDateTime = FormatMoment(VarPtr(Expression), NamedFormat)
End Function

Public Function MonthName(ByVal Month As Long, Optional ByVal Abbreviate As Boolean) As String
    MonthName = NameOfMonth(Month, Abbreviate)
End Function

Public Function WeekdayName(ByVal Weekday As Long, Optional ByVal Abbreviate As Boolean, _
    Optional ByVal FirstDayOfWeek As VbDayOfWeek = vbUseSystemDayOfWeek) As String
    WeekdayName = NameOfWeekday(Weekday, Abbreviate, FirstDayOfWeek)
End Function

' ---------------------------------------------------------------- case

Public Function UCase(Text As String) As String
Attribute UCase.UBE_ArgNames = "String"
    UCase = MapCase(Text, True)
End Function

Public Function LCase(Text As String) As String
Attribute LCase.UBE_ArgNames = "String"
    LCase = MapCase(Text, False)
End Function

' A copy of Text in another case, width or kind of kana, or its bytes in a code page (vbFromUnicode) and back (vbUnicode), that
' of LocaleID's language. (Without LocaleID the compiler calls TextForms.StrConvUser.)
Public Function StrConv(Text As String, ByVal Conversion As VbStrConv, Optional ByVal LocaleID As Long) As String
Attribute StrConv.UBE_ArgNames = "String Conversion LocaleID"
    StrConv = StrConverted(Text, Conversion, LocaleID)
End Function
