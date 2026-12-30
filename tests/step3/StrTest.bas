Attribute VB_Name = "StrTest"
Option Explicit
' Step 3.4: the Strings functions (10-strings.md), Len and LenB of numbers and Types, the Mid statement,
' text to integers (11-numbers.md "Text -> number"), CStr, and the case tables from several threads.
' Every check prints "ok name" or "FAIL name: got [..] want [..]"; the output is ASCII only.

Public Type Rec
    B As Byte
    L As Long
    S As String
    I As Integer
End Type

Public Type Outer
    R As Rec
    Fix(1 To 3) As Integer
    Dyn() As Long
    LL As LongLong
    Flag As Boolean
End Type

Public Type TwoL
    A As Long
    B As Long
End Type

Public Type OneL
    A As Long
End Type

Public Type FourB
    B(3) As Byte
End Type

Private Fails As Long
Private ThreadsDone As Long
Private ThreadFails As Long

Sub Main(): Console.Show
    TestLen
    TestPieces
    TestMidStatement
    TestLSet
    TestTrimSpace
    TestCharacters
    TestSearch
    TestReplace
    TestSplitJoin
    TestCase
    TestToInteger
    TestConversion
    TestNulAndCall
    TestErrors
    TestThreads
    Console.WriteLine "fails " & Fails
End Sub

Sub Chk(ByVal Name As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        Console.WriteLine "ok " & Name
    Else
        Console.WriteLine "FAIL " & Name & ": got [" & Got & "] want [" & Want & "]"
        Fails = Fails + 1
    End If
End Sub

' The units of S as hex numbers, for text that is not ASCII.
Function Units(ByVal S As String) As String
    Dim i As LongLong
    For i = 1 To Len(S)
        If i > 1 Then Units = Units & " "
        Units = Units & AscW(Mid$(S, i, 1))
    Next
End Function

Sub TestLen()
    Dim s As String, b As Byte, i As Integer, l As Long, ll As LongLong, f As Boolean, r As Rec, o As Outer
    s = "hello"
    Chk "len string", Len(s), "5"
    Chk "lenb string", LenB(s), "10"
    Chk "len empty", Len(""), "0"
    Chk "len null", Len(vbNullString), "0"
    Chk "len byte", Len(b), "1"
    Chk "len integer", Len(i), "2"
    Chk "len long", Len(l), "4"
    Chk "len longlong", Len(ll), "8"
    Chk "lenb longlong", LenB(ll), "8"
    Chk "len boolean", Len(f), "2"
    Chk "len expr", Len(s & "ab"), "7"
    Chk "len udt", Len(r), "11"
    Chk "lenb udt", LenB(r), "24"
    Chk "len udt member", Len(r.S), "0"
    r.S = "abc"
    Chk "len udt member 2", Len(r.S), "3"
    Chk "len nested", Len(o), "31"
    Chk "lenb nested", LenB(o), "56"
    Chk "len number result", Len(Len(s)), "8"
End Sub

Sub TestPieces()
    Dim s As String
    s = "abcdef"
    Chk "left", Left$(s, 2), "ab"
    Chk "left 0", Left$(s, 0), ""
    Chk "left long", Left(s, 100), "abcdef"
    Chk "left null is empty", CStr(StrPtr(Left$(vbNullString, 0)) <> 0), "True"
    Chk "right", Right$(s, 2), "ef"
    Chk "right long", Right$(s, 10), "abcdef"
    Chk "mid", Mid$(s, 2, 3), "bcd"
    Chk "mid rest", Mid$(s, 3), "cdef"
    Chk "mid past end", Mid$(s, 7), ""
    Chk "mid far", Mid$(s, 100, 2), ""
    Chk "mid clip", Mid$(s, 5, 10), "ef"
    Chk "mid 0 length", Mid$(s, 2, 0), ""
    Chk "strreverse", StrReverse(s), "fedcba"
    Chk "strreverse null", CStr(StrPtr(StrReverse(vbNullString)) = 0), "True"
    Chk "strreverse empty", StrReverse(""), ""
End Sub

Sub TestMidStatement()
    Dim s As String, a(1) As String, r As Rec
    s = "abcdef"
    Mid(s, 2, 2) = "XYZ"
    Chk "mid stmt length", s, "aXYdef"
    s = "abcdef"
    Mid$(s, 5) = "XYZ"
    Chk "mid stmt clip at end", s, "abcdXY"
    s = "abcdef"
    Mid(s, 1) = "Q"
    Chk "mid stmt short", s, "Qbcdef"
    s = "abcdef"
    Mid(s, 3, 1) = ""
    Chk "mid stmt empty", s, "abcdef"
    s = "abcdef"
    Mid(s, 2) = s
    Chk "mid stmt itself", s, "aabcde"
    a(1) = "hello"
    Mid(a(1), 1, 1) = "J"
    Chk "mid stmt element", a(1), "Jello"
    r.S = "world"
    Mid(r.S, 5) = "D"
    Chk "mid stmt member", r.S, "worlD"
End Sub

Sub TestLSet()
    Dim s As String, a(2) As String, two As TwoL, one As OneL, fb As FourB, r As Rec
    s = "abcde"
    LSet s = "xy"
    Chk "lset pad", "[" & s & "]", "[xy   ]"
    s = "abc"
    LSet s = "wxyz12"
    Chk "lset cut", s, "wxy"
    s = "abcde"
    RSet s = "xy"
    Chk "rset pad", "[" & s & "]", "[   xy]"
    s = "abc"
    RSet s = "wxyz12"
    Chk "rset cut keeps first", s, "wxy"
    s = ""
    LSet s = "abc"
    Chk "lset empty target", s, ""
    s = "12345"
    LSet s = 42
    Chk "lset number", "[" & s & "]", "[42   ]"
    s = "abc"
    LSet s = s
    Chk "lset itself", s, "abc"
    a(1) = "...."
    RSet a(1) = "ab"
    Chk "rset element", "[" & a(1) & "]", "[  ab]"
    r.S = "wide"
    LSet r.S = "n"
    Chk "lset member", "[" & r.S & "]", "[n   ]"
    two.A = 1: two.B = 2: one.A = 7
    LSet two = one
    Chk "lset udt shorter source", two.A & " " & two.B, "7 2"
    two.A = 11: two.B = 22
    LSet one = two
    Chk "lset udt longer source", CStr(one.A), "11"
    one.A = &H4030201
    LSet fb = one
    Chk "lset udt bytes", fb.B(0) & " " & fb.B(1) & " " & fb.B(2) & " " & fb.B(3), "1 2 3 4"
End Sub

Sub TestTrimSpace()
    Dim t As String
    Chk "ltrim", LTrim$("  ab  "), "ab  "
    Chk "rtrim", RTrim$("  ab  "), "  ab"
    Chk "trim", Trim$("  ab  "), "ab"
    Chk "trim all", Trim$("    "), ""
    t = vbTab & " ab" & vbTab
    Chk "trim keeps tab", Units(Trim$(t)), "9 32 97 98 9"
    t = ChrW(&H3000) & "ab" & ChrW(&H3000) & ChrW(&HA0)
    Chk "trim ideographic", Units(Trim$(t)), "97 98 12288 160"
    Chk "trim null", CStr(StrPtr(Trim$(vbNullString)) <> 0), "True"
    Chk "space", "[" & Space$(3) & "]", "[   ]"
    Chk "space 0", Space$(0), ""
    Chk "string text", String$(3, "xyz"), "xxx"
    Chk "string code", String$(4, 65), "AAAA"
    Chk "string code euro", Units(String$(2, 8364)), "8364 8364"
    Chk "string code 321", Units(String$(1, 321)), "321"
    Chk "string 0", String$(0, "a"), ""
End Sub

Sub TestCharacters()
    Dim s As String
    Chk "chr", Chr$(65), "A"
    Chk "chr 233", Units(Chr$(233)), "233"
    Chk "chr 8364", Units(Chr(8364)), "8364"
    Chk "chr 0", Len(Chr$(0)), "1"
    Chk "chrw 65535", Units(ChrW$(65535)), "65535"
    Chk "chrw -1", Units(ChrW$(-1)), "65535"
    Chk "chrw -32768", Units(ChrW$(-32768)), "32768"
    s = ChrW$(&H1F600)
    Chk "chrw pair", Units(s), "55357 56832"
    s = ChrW$(&H10000)
    Chk "chrw pair low", Units(s), "55296 56320"
    s = ChrW$(&H10FFFF)
    Chk "chrw pair high", Units(s), "56319 57343"
    Chk "asc", Asc("A"), "65"
    Chk "asc first", Asc("abc"), "97"
    Chk "asc 8364", Asc(ChrW$(8364)), "8364"
    Chk "ascw 65535", AscW(ChrW$(&HFFFF&)), "65535"
    Chk "ascw pair", AscW(ChrW$(&H1F600)), "55357"
    Chk "chrw ascw", AscW(ChrW$(AscW("z"))), "122"
End Sub

Sub TestSearch()
    Dim s As String
    s = "abcabc"
    Chk "instr 2", InStr(s, "bc"), "2"
    Chk "instr 3", InStr(3, s, "bc"), "5"
    Chk "instr none", InStr(s, "x"), "0"
    Chk "instr start", InStr(1, s, "a"), "1"
    Chk "instr last", InStr(6, s, "c"), "6"
    Chk "instr past", InStr(7, s, "c"), "0"
    Chk "instr empty find", InStr(10, "abc", ""), "10"
    Chk "instr empty find 0", InStr(0, "abc", ""), "0"
    Chk "instr empty find negative", InStr(-1, "abc", ""), "-1"
    Chk "instr empty text", InStr(0, "", "a"), "0"
    Chk "instr both empty", InStr("", ""), "0"
    Chk "instr long find", InStr("ab", "abc"), "0"
    Chk "instr case", InStr("ABC", "b"), "0"
    Chk "instrrev", InStrRev(s, "bc"), "5"
    Chk "instrrev start", InStrRev(s, "bc", 4), "2"
    Chk "instrrev start cut", InStrRev(s, "bc", 5), "2"
    Chk "instrrev start 6", InStrRev(s, "bc", 6), "5"
    Chk "instrrev none", InStrRev(s, "x"), "0"
    Chk "instrrev empty", InStrRev(s, ""), "6"
    Chk "instrrev empty start", InStrRev(s, "", 3), "3"
    Chk "instrrev past", InStrRev(s, "a", 7), "0"
    Chk "instrrev empty text", InStrRev("", "a"), "0"
End Sub

Sub TestReplace()
    Dim r As String
    Chk "replace", Replace("a-b-c", "-", "+"), "a+b+c"
    Chk "replace longer", Replace("a-b-c", "-", "--"), "a--b--c"
    Chk "replace remove", Replace("a-b-c", "-", ""), "abc"
    Chk "replace count", Replace("a-b-c", "-", "+", 1, 1), "a+b-c"
    Chk "replace start", Replace("a-b-c", "-", "+", 3), "b+c"
    Chk "replace start end", Replace("abc", "b", "x", 4), ""
    r = Replace("abc", "b", "x", 5)
    Chk "replace start past", CStr(StrPtr(r) = 0), "True"
    Chk "replace count 0", Replace("a-b", "-", "+", 2, 0), "-b"
    Chk "replace empty find", Replace("abc", "", "x"), "abc"
    Chk "replace none", Replace("abc", "z", "x"), "abc"
    Chk "replace whole", Replace("aaa", "aa", "b"), "ba"
    Chk "replace empty", Replace("", "a", "b"), ""
End Sub

Sub TestSplitJoin()
    Dim p() As String, q() As String, e() As String, two(1, 1) As String
    p = Split("a,b,,c", ",")
    Chk "split count", UBound(p) - LBound(p) + 1, "4"
    Chk "split lbound", LBound(p), "0"
    Chk "split pieces", p(0) & "|" & p(1) & "|" & p(2) & "|" & p(3), "a|b||c"
    p = Split("a b c")
    Chk "split default", UBound(p), "2"
    p = Split("a,b,c,d", ",", 2)
    Chk "split limit", p(0) & "|" & p(1), "a|b,c,d"
    Chk "split limit count", UBound(p), "1"
    p = Split("", ",")
    Chk "split empty", UBound(p), "-1"
    p = Split("abc", ",", 0)
    Chk "split limit 0", UBound(p), "-1"
    p = Split("abc", "")
    Chk "split empty delim", UBound(p) & " " & p(0), "0 abc"
    p = Split("", "")
    Chk "split both empty", UBound(p) & "[" & p(0) & "]", "0[]"
    p = Split("a::b::", "::")
    Chk "split long delim", UBound(p) & " " & p(0) & p(1) & "[" & p(2) & "]", "2 ab[]"
    p = Split("x,y,z", ",")
    Chk "join", Join(p, "-"), "x-y-z"
    Chk "join default", Join(p), "x y z"
    Chk "join empty delim", Join(p, ""), "xyz"
    Chk "join unallocated", CStr(StrPtr(Join(q)) = 0), "True"
    ReDim e(0 To -1)
    Chk "join no elements", CStr(StrPtr(Join(e)) = 0), "True"
    ReDim q(3 To 4)
    q(3) = "m": q(4) = "n"
    Chk "join lower bound", Join(q, "+"), "m+n"
    Chk "join split", Join(Split("1;2;3", ";"), ";"), "1;2;3"
End Sub

Sub TestCase()
    Dim s As String
    Chk "ucase", UCase$("Hello, World 1"), "HELLO, WORLD 1"
    Chk "lcase", LCase$("Hello, World 1"), "hello, world 1"
    Chk "ucase e acute", Units(UCase$(ChrW(233))), "201"
    Chk "ucase y diaeresis", Units(UCase$(ChrW(255))), "376"
    Chk "ucase sharp s", Units(UCase$(ChrW(223))), "223"
    Chk "ucase micro", Units(UCase$(ChrW(181))), "181"
    Chk "ucase dz", Units(UCase$(ChrW(&H1C6))), "452"
    Chk "lcase dz", Units(LCase$(ChrW(&H1C4))), "454"
    Chk "title dz upper", Units(UCase$(ChrW(&H1C5))), "453"
    Chk "title dz lower", Units(LCase$(ChrW(&H1C5))), "453"
    Chk "ucase dotless i", Units(UCase$(ChrW(&H131))), "305"
    Chk "lcase dotted I", Units(LCase$(ChrW(&H130))), "304"
    Chk "ucase i", UCase$("i"), "I"
    Chk "ucase greek", Units(UCase$(ChrW(&H3B1))), "913"
    Chk "lcase cyrillic", Units(LCase$(ChrW(&H416))), "1078"
    Chk "ucase fullwidth", Units(UCase$(ChrW(&HFF41))), "65313"
    s = ChrW(&H10428) & "a"
    Chk "ucase deseret", Units(UCase$(s)), "55297 56320 65"
    s = ChrW(&H10400) & "A"
    Chk "lcase deseret", Units(LCase$(s)), "55297 56360 97"
    s = ChrW(&HD801) & "a"
    Chk "ucase lone surrogate", Units(UCase$(s)), "55297 65"
    Chk "ucase null", CStr(StrPtr(UCase$(vbNullString)) <> 0), "True"
    Chk "ucase length", Len(UCase$(ChrW(223) & "x")), "2"
End Sub

Sub TestToInteger()
    Dim l As Long, i As Integer, b As Byte, ll As LongLong
    Chk "clng", CLng("123"), "123"
    Chk "clng blanks", CLng("  -12 "), "-12"
    Chk "clng tab", CLng(vbTab & "7" & vbCrLf), "7"
    Chk "clng nbsp", CLng(ChrW(&HA0) & "8" & ChrW(&H3000)), "8"
    Chk "clng thousands", CLng("1,234"), "1234"
    Chk "clng thousands any", CLng("1,2,3"), "123"
    Chk "clng parens", CLng("(5)"), "-5"
    Chk "clng trailing minus", CLng("5-"), "-5"
    Chk "clng trailing plus", CLng("5+"), "5"
    Chk "clng plus", CLng("+5"), "5"
    Chk "clng dollar", CLng("$5"), "5"
    Chk "clng dollar after", CLng("5$"), "5"
    Chk "clng dollar minus", CLng("-$5"), "-5"
    Chk "clng minus blank", CLng("- 5"), "-5"
    Chk "clng half even 2.5", CLng("2.5"), "2"
    Chk "clng half even 3.5", CLng("3.5"), "4"
    Chk "clng half up", CLng("2.50001"), "3"
    Chk "clng half neg", CLng("-2.5"), "-2"
    Chk "clng half neg 3", CLng("-3.5"), "-4"
    Chk "clng point 5", CLng(".5"), "0"
    Chk "clng point 6", CLng(".6"), "1"
    Chk "clng 1.5", CLng("1.5"), "2"
    Chk "clng small", CLng("0.05"), "0"
    Chk "clng trailing point", CLng("5."), "5"
    Chk "clng exponent", CLng("1E3"), "1000"
    Chk "clng exponent d", CLng("1.5D1"), "15"
    Chk "clng exponent minus", CLng("25e-1"), "2"
    Chk "clng exponent plus", CLng("2E+2"), "200"
    Chk "clng tiny exponent", CLng("1E-400"), "0"
    Chk "clng zeros", CLng("000120"), "120"
    Chk "clng zero", CLng("0"), "0"
    Chk "clng max", CLng("2147483647"), "2147483647"
    Chk "clng min", CLng("-2147483648"), "-2147483648"
    Chk "clng max round", CLng("2147483647.4"), "2147483647"
    Chk "cint hex", CInt("&HFFFF"), "-1"
    Chk "cint hex 8000", CInt("&H8000"), "-32768"
    Chk "cint hex 32", CInt("&HFFFFFFFE"), "-2"
    Chk "cint hex 32 low", CInt("&HFFFF8000"), "-32768"
    Chk "cint octal 32", CInt("&O37777777777"), "-1"
    Chk "clng hex", CLng("&HFFFFFFFF"), "-1"
    Chk "clng hex small", CLng("&HFF"), "255"
    Chk "clng hex lower", CLng("&hff"), "255"
    Chk "clng hex leading zeros", CLng("&H0000000000FF"), "255"
    Chk "clng hex blanks", CLng("  &H10  "), "16"
    Chk "clng octal", CLng("&O17"), "15"
    Chk "clng octal bare", CLng("&17"), "15"
    Chk "clng hex zero", CLng("&H0"), "0"
    Chk "clnglng hex 32", CLngLng("&HFFFFFFFF"), "4294967295"
    Chk "clnglng hex 64", CLngLng("&HFFFFFFFFFFFFFFFF"), "-1"
    Chk "clnglng hex top", CLngLng("&H8000000000000000"), "-9223372036854775808"
    Chk "clnglng octal 64", CLngLng("&O1777777777777777777777"), "-1"
    Chk "clnglng max", CLngLng("9223372036854775807"), "9223372036854775807"
    Chk "clnglng min", CLngLng("-9223372036854775808"), "-9223372036854775808"
    Chk "clnglng round", CLngLng("9223372036854775806.5"), "9223372036854775806"
    Chk "cint", CInt("-32768.4"), "-32768"
    Chk "cbyte", CByte("255"), "255"
    l = "42"
    Chk "assign text to long", l, "42"
    i = " 7 "
    Chk "assign text to integer", i, "7"
    b = "200"
    Chk "assign text to byte", b, "200"
    ll = "1E18"
    Chk "assign text to longlong", ll, "1000000000000000000"
    Chk "text in arithmetic", CLng("3") + 4, "7"
End Sub

Sub TestConversion()
    Dim b As Boolean
    Chk "cstr number", CStr(42), "42"
    Chk "cstr negative", CStr(-7), "-7"
    Chk "cstr boolean", CStr(True), "True"
    Chk "cstr text", CStr("x"), "x"
    Chk "cint", CInt(300), "300"
    Chk "cbyte true", CByte(True), "255"
    Chk "cbool", CBool(5), "True"
    Chk "cbool 0", CBool(0), "False"
    Chk "clng boolean", CLng(True), "-1"
    Chk "clnglng", CLngLng(2147483647) + 1, "2147483648"
    Chk "clngptr", CLngPtr(5), "5"
End Sub

' Each case raises an error or not; the result is Err.Number (0: no error).
Function Try(ByVal K As Long) As Long
    Dim s As String, l As Long, i As Integer, b As Byte, ll As LongLong, p() As String, two(1, 1) As String
    On Error GoTo Failed
    s = "abc"
    Select Case K
    Case 1: s = Left$(s, -1)
    Case 2: s = Right$(s, -1)
    Case 3: s = Mid$(s, 0)
    Case 4: s = Mid$(s, 1, -1)
    Case 5: s = Mid$(s, 0, -1)
    Case 6: Mid(s, 4) = "x"
    Case 7: Mid(s, 0) = "x"
    Case 8: Mid(s, 1, -1) = "x"
    Case 9: s = "": Mid(s, 1) = "x"
    Case 10: s = Space$(-1)
    Case 11: s = String$(-1, "a")
    Case 12: s = String$(2, "")
    Case 13: s = String$(2, 65536)
    Case 14: s = String$(2, -1)
    Case 15: s = Chr$(65536)
    Case 16: s = Chr$(-1)
    Case 17: s = ChrW$(-32769)
    Case 18: s = ChrW$(&H110000)
    Case 19: l = Asc("")
    Case 20: l = AscW(vbNullString)
    Case 21: ll = InStr(0, "abc", "a")
    Case 22: ll = InStr(-1, "abc", "")   ' no error: an empty String2 gives Start unchecked
    Case 23: ll = InStrRev("abc", "a", 0)
    Case 24: ll = InStrRev("abc", "a", -2)
    Case 25: s = Replace("abc", "a", "b", 0)
    Case 26: s = Replace("abc", "a", "b", 1, -2)
    Case 27: p = Split("abc", ",", -2)
    Case 28: s = Join(two)
    Case 29: l = CLng("abc")
    Case 30: l = CLng("")
    Case 31: l = CLng(vbNullString)
    Case 32: l = CLng("+")
    Case 33: l = CLng(".")
    Case 34: l = CLng("$")
    Case 35: l = CLng("1E")
    Case 36: l = CLng("1 2")
    Case 37: l = CLng("2147483648")
    Case 38: l = CLng("-2147483649")
    Case 39: i = CInt("32767.5")
    Case 40: b = CByte("300")
    Case 41: b = CByte("-1")
    Case 42: l = CLng("&H")
    Case 43: l = CLng("&H100000000")
    Case 44: i = CInt("&H10000")
    Case 45: ll = CLngLng("&H10000000000000000")
    Case 46: ll = CLngLng("9223372036854775808")
    Case 47: l = CLng("(5")
    Case 48: l = CLng("--5")
    Case 49: l = CLng("1E99999999")
    Case 50: l = CLng("&H1G")
    Case 51: l = CLng("1.2.3")
    Case 52: l = CLng("5)")
    Case 53: l = CLng("-5-")
    Case 54: l = CLng(",5")
    Case 55: l = CLng("&O8")
    Case 56: ll = CLngLng("-9223372036854775808.5")
    Case 57: l = "x"
    Case 58: s = Mid$(s, 1, 1): Mid(s, 2) = "x"
    End Select
    Exit Function
Failed:
    Try = Err.Number
End Function

Sub TestErrors()
    Dim k As Long, want As String
    want = "5 5 5 5 5 5 5 5 5 5 5 5 5 5 5 5 5 5 5 5 5 0 5 5 5 5 5 5 13 13 13 13 13 13 13 13 6 6 6 6 6 13 6 6 6 6 13 13 6 13 13 13 13 13 13 0 13 5"
    Dim got As String
    For k = 1 To 58
        If k > 1 Then got = got & " "
        got = got & Try(k)
    Next
    Chk "errors", got, want
End Sub

' Number text ends at its first Chr(0); the Strings forms also work as a Call statement.
Sub TestNulAndCall()
    Dim s As String
    Chk "clng nul", CLng("12" & Chr(0) & "x"), "12"
    Chk "clng nul end", CLng(" 7 " & Chr(0)), "7"
    Chk "clng hex nul", CLng("&H1F" & Chr(0) & "zz"), "31"
    Chk "cint nul", CInt("-3" & Chr(0) & Chr(0)), "-3"
    s = "abc"
    Call InStr(s, "b")
    Call String(3, "x")
    Call Len(s)
    Chk "call forms", s, "abc"
End Sub

' The case tables are made by the first thread that needs them: several threads at once.
Sub CaseWorker(ByVal Id As Long)
    Dim k As Long, s As String
    For k = 1 To 200
        s = UCase$("abc" & ChrW(233) & Id)
        If s <> "ABC" & ChrW(201) & Id Then AtomicAdd ThreadFails, 1
        s = LCase$("XYZ" & ChrW(&H416))
        If s <> "xyz" & ChrW(&H436) Then AtomicAdd ThreadFails, 1
    Next
    If AtomicAdd(ThreadsDone, 1) = 8 Then
        Chk "case threads", CStr(ThreadFails), "0"
    End If
End Sub

Sub TestThreads()
    Dim t As Long
    For t = 1 To 8
        CallNew CaseWorker(t)
    Next
End Sub
