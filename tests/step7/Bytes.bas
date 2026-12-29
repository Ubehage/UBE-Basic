Attribute VB_Name = "Bytes"
' The byte functions, StrConv, ChrA/AscA, MacID and ObjPtr (vb6-lang/10-strings.md); vb6-lang/measure/m126-bytes runs the same
' in VB6.
Option Explicit
Private co As Collection, cp As Collection

Private Function Units(ByVal s As String) As String
    Dim i As Long
    For i = 1 To Len(s)
        Units = Units & Right$("000" & Hex$(AscW(Mid$(s, i, 1))), 4) & " "
    Next
End Function

' The bytes of s by the code page of a locale.
Private Function Dump(ByVal s As String, ByVal Lcid As Long) As String
    Dim b() As Byte, i As Long
    b = StrConv(s, vbFromUnicode, Lcid)
    For i = 0 To UBound(b)
        Dump = Dump & Right$("0" & Hex$(b(i)), 2) & " "
    Next
End Function

' The characters of the bytes given in hex.
Private Function Back(ByVal h As String, ByVal Lcid As Long) As String
    Dim b() As Byte, i As Long
    ReDim b(0 To Len(h) \ 2 - 1)
    For i = 0 To UBound(b)
        b(i) = CByte("&H" & Mid$(h, i * 2 + 1, 2))
    Next
    Back = Units(StrConv(b, vbUnicode, Lcid))
End Function

Private Sub Statement()
    Dim s As String, v As Variant, f As String * 4, b() As Byte, i As Long
    On Error Resume Next
    s = "abcdef": MidB(s, 3, 2) = "XYZ": R "MidB 3, 2", s
    s = "abcdef": MidB(s, 2) = ChrB$(1): R "MidB 2", Units(s)
    s = "abcdef": MidB(s, 5) = "123456789": R "MidB 5", s
    s = "abcdef": MidB(s, 13) = "1": R "MidB 13", s
    s = "abcdef": MidB(s, 12) = "1": R "MidB 12", Units(s)
    s = "abcdef": MidB(s, 0) = "1": R "MidB 0", s
    s = "abcdef": MidB(s, 1, -1) = "1": R "MidB 1, -1", s
    s = "": MidB(s, 1) = "1": R "MidB of nothing", s
    v = "abcdef": MidB(v, 3, 2) = "X": R "MidB Variant", v
    v = 123456: MidB(v, 3, 2) = "X": R "MidB Variant number", v
    f = "abcd": MidB(f, 3) = "XYZ123": R "MidB fixed", f
    b = "abc": R "bytes of a text", UBound(b) & " " & b(0) & " " & b(1)
    b = StrConv("abc", vbFromUnicode): R "bytes", UBound(b) & " " & b(0) & " " & b(1)
    s = b: R "text of bytes", LenB(s)
    R "LenB of bytes to text", LenB(CStr(b))
    s = StrConv(b, vbUnicode): R "back", s
    b = LeftB$("abc", 3): R "odd bytes", UBound(b)
    s = b: R "odd text", LenB(s)
End Sub

Private Sub Part1()
    Dim X As Variant
    On Error Resume Next
    Err.Clear: X = Empty: X = LeftB$("abc", 3): R "LeftB$(""abc"", 3)", X
    Err.Clear: X = Empty: X = LenB(LeftB$("abc", 3)): R "LenB(LeftB$(""abc"", 3))", X
    Err.Clear: X = Empty: X = Len(LeftB$("abc", 3)): R "Len(LeftB$(""abc"", 3))", X
    Err.Clear: X = Empty: X = LenB(LeftB$("abc", 99)): R "LenB(LeftB$(""abc"", 99))", X
    Err.Clear: X = Empty: X = LeftB$("abc", 0): R "LeftB$(""abc"", 0)", X
    Err.Clear: X = Empty: X = StrPtr(LeftB$(vbNullString, 0)) <> 0: R "StrPtr(LeftB$(vbNullString, 0)) <> 0", X
    Err.Clear: X = Empty: X = LeftB$("abc", -1): R "LeftB$(""abc"", -1)", X
    Err.Clear: X = Empty: X = LeftB("abc", 2): R "LeftB(""abc"", 2)", X
    Err.Clear: X = Empty: X = LeftB(Null, 2): R "LeftB(Null, 2)", X
    Err.Clear: X = Empty: X = LeftB(Null, -1): R "LeftB(Null, -1)", X
    Err.Clear: X = Empty: X = LeftB$(Null, 2): R "LeftB$(Null, 2)", X
    Err.Clear: X = Empty: X = LeftB(1234, 4): R "LeftB(1234, 4)", X
    Err.Clear: X = Empty: X = RightB$("abc", 2): R "RightB$(""abc"", 2)", X
    Err.Clear: X = Empty: X = LenB(RightB$("abc", 3)): R "LenB(RightB$(""abc"", 3))", X
    Err.Clear: X = Empty: X = AscB(RightB$("abc", 3)): R "AscB(RightB$(""abc"", 3))", X
    Err.Clear: X = Empty: X = RightB("abc", 4): R "RightB(""abc"", 4)", X
    Err.Clear: X = Empty: X = RightB(Null, 4): R "RightB(Null, 4)", X
    Err.Clear: X = Empty: X = RightB$("abc", -1): R "RightB$(""abc"", -1)", X
    Err.Clear: X = Empty: X = MidB$("abcdef", 3, 4): R "MidB$(""abcdef"", 3, 4)", X
    Err.Clear: X = Empty: X = MidB$("abcdef", 3): R "MidB$(""abcdef"", 3)", X
    Err.Clear: X = Empty: X = LenB(MidB$("abcdef", 2, 3)): R "LenB(MidB$(""abcdef"", 2, 3))", X
    Err.Clear: X = Empty: X = AscB(MidB$("abcdef", 2, 3)): R "AscB(MidB$(""abcdef"", 2, 3))", X
    Err.Clear: X = Empty: X = MidB$("abc", 7): R "MidB$(""abc"", 7)", X
    Err.Clear: X = Empty: X = MidB$("abc", 100, 5): R "MidB$(""abc"", 100, 5)", X
    Err.Clear: X = Empty: X = MidB$("abc", 0): R "MidB$(""abc"", 0)", X
    Err.Clear: X = Empty: X = MidB$("abc", 1, -1): R "MidB$(""abc"", 1, -1)", X
    Err.Clear: X = Empty: X = MidB("abc", 1, Null): R "MidB(""abc"", 1, Null)", X
    Err.Clear: X = Empty: X = MidB(Null, 1, 2): R "MidB(Null, 1, 2)", X
    Err.Clear: X = Empty: X = MidB(Null, 0, 2): R "MidB(Null, 0, 2)", X
    Err.Clear: X = Empty: X = MidB$("abcdef", 3, 2 ^ 20): R "MidB$(""abcdef"", 3, 2 ^ 20)", X
    Err.Clear: X = Empty: X = AscB("A"): R "AscB(""A"")", X
    Err.Clear: X = Empty: X = AscB(ChrW$(&H20AC)): R "AscB(ChrW$(&H20AC))", X
    Err.Clear: X = Empty: X = AscB(""): R "AscB("""")", X
    Err.Clear: X = Empty: X = AscB(ChrB$(200)): R "AscB(ChrB$(200))", X
    Err.Clear: X = Empty: X = TypeName(AscB("a")): R "TypeName(AscB(""a""))", X
    Err.Clear: X = Empty: X = AscB(Null): R "AscB(Null)", X
    Err.Clear: X = Empty: X = LenB(ChrB$(65)): R "LenB(ChrB$(65))", X
    Err.Clear: X = Empty: X = Len(ChrB$(65)): R "Len(ChrB$(65))", X
    Err.Clear: X = Empty: X = ChrB$(65) & ChrB$(0) = "A": R "ChrB$(65) & ChrB$(0) = ""A""", X
    Err.Clear: X = Empty: X = ChrB(65) & ChrB(66): R "ChrB(65) & ChrB(66)", X
End Sub

Private Sub Part2()
    Dim X As Variant
    On Error Resume Next
    Err.Clear: X = Empty: X = AscW(ChrB$(65) & ChrB$(66)): R "AscW(ChrB$(65) & ChrB$(66))", X
    Err.Clear: X = Empty: X = ChrB(256): R "ChrB(256)", X
    Err.Clear: X = Empty: X = ChrB(-1): R "ChrB(-1)", X
    Err.Clear: X = Empty: X = TypeName(ChrB(65)): R "TypeName(ChrB(65))", X
    Err.Clear: X = Empty: X = InStrB("abcabc", "c"): R "InStrB(""abcabc"", ""c"")", X
    Err.Clear: X = Empty: X = InStrB(6, "abcabc", "c"): R "InStrB(6, ""abcabc"", ""c"")", X
    Err.Clear: X = Empty: X = InStrB(7, "abcabc", ""): R "InStrB(7, ""abcabc"", """")", X
    Err.Clear: X = Empty: X = InStrB(1, "abc", ""): R "InStrB(1, ""abc"", """")", X
    Err.Clear: X = Empty: X = InStrB(5, "ab", ""): R "InStrB(5, ""ab"", """")", X
    Err.Clear: X = Empty: X = InStrB(4, "ab", ""): R "InStrB(4, ""ab"", """")", X
    Err.Clear: X = Empty: X = InStrB(0, "abc", "b"): R "InStrB(0, ""abc"", ""b"")", X
    Err.Clear: X = Empty: X = InStrB(0, "", "b"): R "InStrB(0, """", ""b"")", X
    Err.Clear: X = Empty: X = InStrB("", ""): R "InStrB("""", """")", X
    Err.Clear: X = Empty: X = InStrB("abc", ""): R "InStrB(""abc"", """")", X
    Err.Clear: X = Empty: X = InStrB("abc", ChrB$(0)): R "InStrB(""abc"", ChrB$(0))", X
    Err.Clear: X = Empty: X = InStrB(3, "abc", ChrB$(0)): R "InStrB(3, ""abc"", ChrB$(0))", X
    Err.Clear: X = Empty: X = InStrB(1, "ABC", "b", 1): R "InStrB(1, ""ABC"", ""b"", 1)", X
    Err.Clear: X = Empty: X = InStrB(1, "ABC", "b", 7): R "InStrB(1, ""ABC"", ""b"", 7)", X
    Err.Clear: X = Empty: X = InStrB(1, Null, "b"): R "InStrB(1, Null, ""b"")", X
    Err.Clear: X = Empty: X = InStrB(0, Null, "b"): R "InStrB(0, Null, ""b"")", X
    Err.Clear: X = Empty: X = InStrB(1, "abc", Null): R "InStrB(1, ""abc"", Null)", X
    Err.Clear: X = Empty: X = InStrB(Null, "abc", "a"): R "InStrB(Null, ""abc"", ""a"")", X
    Err.Clear: X = Empty: X = InStrB("abc", Null): R "InStrB(""abc"", Null)", X
    Err.Clear: X = Empty: X = InStrB(1, "abc", "abcd"): R "InStrB(1, ""abc"", ""abcd"")", X
    Err.Clear: X = Empty: X = InStrB("aab", "ab"): R "InStrB(""aab"", ""ab"")", X
    Err.Clear: X = Empty: X = LenB("abc" & ChrB$(7)): R "LenB(""abc"" & ChrB$(7))", X
    Err.Clear: X = Empty: X = Len("abc" & ChrB$(7)): R "Len(""abc"" & ChrB$(7))", X
    Err.Clear: X = Empty: X = UCase$(LeftB$("abc", 3)): R "UCase$(LeftB$(""abc"", 3))", X
    Err.Clear: X = Empty: X = LenB(StrReverse(LeftB$("abc", 5))): R "LenB(StrReverse(LeftB$(""abc"", 5)))", X
    Err.Clear: X = Empty: X = StrConv("abc DEF", vbUpperCase): R "StrConv(""abc DEF"", vbUpperCase)", X
    Err.Clear: X = Empty: X = StrConv("abc DEF", vbLowerCase): R "StrConv(""abc DEF"", vbLowerCase)", X
    Err.Clear: X = Empty: X = StrConv("the QUICK brown-fox o'neill mr.smith", vbProperCase): R "StrConv(""the QUICK brown-fox o'neill mr.smith"", vbProperCase)", X
    Err.Clear: X = Empty: X = StrConv("a" & vbTab & "b" & vbCrLf & "c" & Chr$(0) & "d" & Chr$(11) & "e" & Chr$(12) & "f" & Chr$(160) & "g" & Chr$(31) & "h", vbProperCase): R "StrConv(""a"" & vbTab & ""b"" & vbCrLf & ""c"" & Chr$(0) & ""d"" & Chr$(11) & ""e"" & Chr$(12) & ""f"" & Chr$(160) & ""g"" & Chr$(31) & ""h"", vbProperCase)", X
    Err.Clear: X = Empty: X = StrConv("1abc 2nd a", vbProperCase): R "StrConv(""1abc 2nd a"", vbProperCase)", X
    Err.Clear: X = Empty: X = StrConv("  two  spaces", vbProperCase): R "StrConv(""  two  spaces"", vbProperCase)", X
    Err.Clear: X = Empty: X = StrConv("", vbProperCase): R "StrConv("""", vbProperCase)", X
    Err.Clear: X = Empty: X = StrConv("abc", 0): R "StrConv(""abc"", 0)", X
    Err.Clear: X = Empty: X = StrConv(Null, vbUpperCase): R "StrConv(Null, vbUpperCase)", X
    Err.Clear: X = Empty: X = StrConv(Null, 0): R "StrConv(Null, 0)", X
    Err.Clear: X = Empty: X = StrConv(Empty, vbUpperCase): R "StrConv(Empty, vbUpperCase)", X
End Sub

Private Sub Part3()
    Dim X As Variant
    On Error Resume Next
    Err.Clear: X = Empty: X = StrConv(12.5, vbUpperCase): R "StrConv(12.5, vbUpperCase)", X
    Err.Clear: X = Empty: X = StrConv(True, vbUpperCase): R "StrConv(True, vbUpperCase)", X
    Err.Clear: X = Empty: X = StrConv("abc", -1): R "StrConv(""abc"", -1)", X
    Err.Clear: X = Empty: X = StrConv("abc", 256): R "StrConv(""abc"", 256)", X
    Err.Clear: X = Empty: X = StrConv("abc", 255): R "StrConv(""abc"", 255)", X
    Err.Clear: X = Empty: X = StrConv("abc", 65): R "StrConv(""abc"", 65)", X
    Err.Clear: X = Empty: X = StrConv("abc", 129): R "StrConv(""abc"", 129)", X
    Err.Clear: X = Empty: X = StrConv("abc", 192): R "StrConv(""abc"", 192)", X
    Err.Clear: X = Empty: X = StrConv("abc", 12, &H411): R "StrConv(""abc"", 12, &H411)", X
    Err.Clear: X = Empty: X = StrConv("abc", 48, &H411): R "StrConv(""abc"", 48, &H411)", X
    Err.Clear: X = Empty: X = StrConv("abc", vbUpperCase, 0): R "StrConv(""abc"", vbUpperCase, 0)", X
    Err.Clear: X = Empty: X = StrConv("abc", vbUpperCase, 1): R "StrConv(""abc"", vbUpperCase, 1)", X
    Err.Clear: X = Empty: X = StrConv("abc", vbUpperCase, 2): R "StrConv(""abc"", vbUpperCase, 2)", X
    Err.Clear: X = Empty: X = StrConv("abc", vbUpperCase, 3): R "StrConv(""abc"", vbUpperCase, 3)", X
    Err.Clear: X = Empty: X = StrConv("abc", vbUpperCase, 5): R "StrConv(""abc"", vbUpperCase, 5)", X
    Err.Clear: X = Empty: X = StrConv("abc", vbUpperCase, &H409): R "StrConv(""abc"", vbUpperCase, &H409)", X
    Err.Clear: X = Empty: X = StrConv("abc", vbUpperCase, 1024): R "StrConv(""abc"", vbUpperCase, 1024)", X
    Err.Clear: X = Empty: X = StrConv("abc", vbUpperCase, 2048): R "StrConv(""abc"", vbUpperCase, 2048)", X
    Err.Clear: X = Empty: X = StrConv("abc", vbUpperCase, 9999): R "StrConv(""abc"", vbUpperCase, 9999)", X
    Err.Clear: X = Empty: X = StrConv("abc", vbUpperCase, -1): R "StrConv(""abc"", vbUpperCase, -1)", X
    Err.Clear: X = Empty: X = TypeName(StrConv("abc", vbUpperCase)): R "TypeName(StrConv(""abc"", vbUpperCase))", X
    Err.Clear: X = Empty: X = TypeName(StrConv("abc", vbFromUnicode)): R "TypeName(StrConv(""abc"", vbFromUnicode))", X
    Err.Clear: X = Empty: X = LenB(StrConv("abc", vbFromUnicode)): R "LenB(StrConv(""abc"", vbFromUnicode))", X
    Err.Clear: X = Empty: X = AscB(StrConv("abc", vbFromUnicode)): R "AscB(StrConv(""abc"", vbFromUnicode))", X
    Err.Clear: X = Empty: X = StrConv(StrConv("abc", vbFromUnicode), vbUnicode): R "StrConv(StrConv(""abc"", vbFromUnicode), vbUnicode)", X
    Err.Clear: X = Empty: X = StrConv("ab", vbUnicode): R "StrConv(""ab"", vbUnicode)", X
    Err.Clear: X = Empty: X = LenB(StrConv(ChrB$(65), vbUnicode)): R "LenB(StrConv(ChrB$(65), vbUnicode))", X
    Err.Clear: X = Empty: X = StrConv(ChrB$(128) & ChrB$(233), vbUnicode): R "StrConv(ChrB$(128) & ChrB$(233), vbUnicode)", X
    Err.Clear: X = Empty: X = Dump(ChrW$(&H20AC) & ChrW$(&H141) & ChrW$(&HFF21) & ChrW$(&H3042) & "x", 0): R "Dump(ChrW$(&H20AC) & ChrW$(&H141) & ChrW$(&HFF21) & ChrW$(&H3042) & ""x"", 0)", X
    Err.Clear: X = Empty: X = Dump(ChrW$(&H20AC) & ChrW$(&H141) & ChrW$(&HFF21) & ChrW$(&H3042) & "x", &H409): R "Dump(ChrW$(&H20AC) & ChrW$(&H141) & ChrW$(&HFF21) & ChrW$(&H3042) & ""x"", &H409)", X
    Err.Clear: X = Empty: X = Dump(ChrW$(&H20AC) & ChrW$(&H141) & ChrW$(&HFF21) & ChrW$(&H3042) & "x", &H411): R "Dump(ChrW$(&H20AC) & ChrW$(&H141) & ChrW$(&HFF21) & ChrW$(&H3042) & ""x"", &H411)", X
    Err.Clear: X = Empty: X = Dump(ChrW$(&H20AC) & ChrW$(&H141) & ChrW$(&HFF21) & ChrW$(&H3042) & "x", &H415): R "Dump(ChrW$(&H20AC) & ChrW$(&H141) & ChrW$(&HFF21) & ChrW$(&H3042) & ""x"", &H415)", X
    Err.Clear: X = Empty: X = Dump(ChrW$(&H20AC) & ChrW$(&H141) & ChrW$(&HFF21) & ChrW$(&H3042) & "x", &H419): R "Dump(ChrW$(&H20AC) & ChrW$(&H141) & ChrW$(&HFF21) & ChrW$(&H3042) & ""x"", &H419)", X
    Err.Clear: X = Empty: X = Dump(ChrW$(&H416) & ChrW$(&H3B1) & ChrW$(&H5D0) & ChrW$(&HE9), &H419): R "Dump(ChrW$(&H416) & ChrW$(&H3B1) & ChrW$(&H5D0) & ChrW$(&HE9), &H419)", X
    Err.Clear: X = Empty: X = Dump(ChrW$(&H416) & ChrW$(&H3B1) & ChrW$(&H5D0) & ChrW$(&HE9), &H408): R "Dump(ChrW$(&H416) & ChrW$(&H3B1) & ChrW$(&H5D0) & ChrW$(&HE9), &H408)", X
    Err.Clear: X = Empty: X = Dump(ChrW$(&H416) & ChrW$(&H3B1) & ChrW$(&H5D0) & ChrW$(&HE9), &H40D): R "Dump(ChrW$(&H416) & ChrW$(&H3B1) & ChrW$(&H5D0) & ChrW$(&HE9), &H40D)", X
    Err.Clear: X = Empty: X = Dump(ChrW$(&H416) & ChrW$(&H3B1) & ChrW$(&H5D0) & ChrW$(&HE9), &H804): R "Dump(ChrW$(&H416) & ChrW$(&H3B1) & ChrW$(&H5D0) & ChrW$(&HE9), &H804)", X
    Err.Clear: X = Empty: X = Dump(ChrW$(&H416) & ChrW$(&H3B1) & ChrW$(&H5D0) & ChrW$(&HE9), &H404): R "Dump(ChrW$(&H416) & ChrW$(&H3B1) & ChrW$(&H5D0) & ChrW$(&HE9), &H404)", X
    Err.Clear: X = Empty: X = Dump(ChrW$(&H416) & ChrW$(&H3B1) & ChrW$(&H5D0) & ChrW$(&HE9), &H412): R "Dump(ChrW$(&H416) & ChrW$(&H3B1) & ChrW$(&H5D0) & ChrW$(&HE9), &H412)", X
    Err.Clear: X = Empty: X = Dump(ChrW$(&HD83D) & ChrW$(&HDE00) & "x", 0): R "Dump(ChrW$(&HD83D) & ChrW$(&HDE00) & ""x"", 0)", X
End Sub

Private Sub Part4()
    Dim X As Variant
    On Error Resume Next
    Err.Clear: X = Empty: X = Back("82A08140FF81", &H411): R "Back(""82A08140FF81"", &H411)", X
    Err.Clear: X = Empty: X = Back("82A0C0", &H804): R "Back(""82A0C0"", &H804)", X
    Err.Clear: X = Empty: X = Back("80A5B4", &H408): R "Back(""80A5B4"", &H408)", X
    Err.Clear: X = Empty: X = Units(StrConv("abc " & ChrW$(&HFF71), vbWide, &H411)): R "Units(StrConv(""abc "" & ChrW$(&HFF71), vbWide, &H411))", X
    Err.Clear: X = Empty: X = Units(StrConv(ChrW$(&H30AC) & ChrW$(&HFF22) & ChrW$(&H3000), vbNarrow, &H411)): R "Units(StrConv(ChrW$(&H30AC) & ChrW$(&HFF22) & ChrW$(&H3000), vbNarrow, &H411))", X
    Err.Clear: X = Empty: X = Units(StrConv(ChrW$(&HFF76) & ChrW$(&HFF9E) & ChrW$(&HFF9F), vbWide, &H411)): R "Units(StrConv(ChrW$(&HFF76) & ChrW$(&HFF9E) & ChrW$(&HFF9F), vbWide, &H411))", X
    Err.Clear: X = Empty: X = Units(StrConv(ChrW$(&HFF8A) & ChrW$(&HFF9F) & "\", vbWide, &H411)): R "Units(StrConv(ChrW$(&HFF8A) & ChrW$(&HFF9F) & ""\"", vbWide, &H411))", X
    Err.Clear: X = Empty: X = Units(StrConv(ChrW$(&H3042) & "a", vbKatakana, &H411)): R "Units(StrConv(ChrW$(&H3042) & ""a"", vbKatakana, &H411))", X
    Err.Clear: X = Empty: X = Units(StrConv(ChrW$(&H30AC) & "a", vbHiragana, &H411)): R "Units(StrConv(ChrW$(&H30AC) & ""a"", vbHiragana, &H411))", X
    Err.Clear: X = Empty: X = Units(StrConv(ChrW$(&H304C) & "a", vbKatakana + vbNarrow, &H411)): R "Units(StrConv(ChrW$(&H304C) & ""a"", vbKatakana + vbNarrow, &H411))", X
    Err.Clear: X = Empty: X = Units(StrConv(ChrW$(&HFF76) & ChrW$(&HFF9E) & "a", vbHiragana + vbWide + vbUpperCase, &H411)): R "Units(StrConv(ChrW$(&HFF76) & ChrW$(&HFF9E) & ""a"", vbHiragana + vbWide + vbUpperCase, &H411))", X
    Err.Clear: X = Empty: X = Units(StrConv("the end", vbProperCase + vbWide, &H411)): R "Units(StrConv(""the end"", vbProperCase + vbWide, &H411))", X
    Err.Clear: X = Empty: X = MacID("TEXT"): R "MacID(""TEXT"")", X
    Err.Clear: X = Empty: X = MacID("ab"): R "MacID(""ab"")", X
    Err.Clear: X = Empty: X = MacID(""): R "MacID("""")", X
    Err.Clear: X = Empty: X = MacID("abcdef"): R "MacID(""abcdef"")", X
    Err.Clear: X = Empty: X = ObjPtr(Nothing): R "ObjPtr(Nothing)", X
    Err.Clear: X = Empty: X = ObjPtr(co) <> 0: R "ObjPtr(co) <> 0", X
    Err.Clear: X = Empty: X = ObjPtr(co) = ObjPtr(cp): R "ObjPtr(co) = ObjPtr(cp)", X
End Sub

Sub Main()
    OpenReport
    Set co = New Collection: Set cp = co
    Part1
    Part2
    Part3
    Part4
    Statement
#If UBE Then
    Classic
#End If
    CloseReport
End Sub

#If UBE Then
' What VB6 does not have.
Private Sub Classic()
    Dim i As Long, n As Long, X As Variant
    On Error Resume Next
    X = Empty: X = Units(ChrA$(128)): R "ChrA(128)", X
    X = Empty: X = Units(ChrA$(129)): R "ChrA(129)", X
    X = Empty: X = Units(ChrA(159)): R "ChrA(159)", X
    X = Empty: X = Units(ChrA(233)): R "ChrA(233)", X
    X = Empty: X = ChrA(256): R "ChrA(256)", X
    X = Empty: X = ChrA(-1): R "ChrA(-1)", X
    X = Empty: X = AscA(ChrW$(8364) & "x"): R "AscA(euro)", X
    X = Empty: X = AscA(ChrW$(&H141)): R "AscA(L with stroke)", X
    X = Empty: X = AscA(""): R "AscA()", X
    X = Empty: X = AscA(ChrW$(128)): R "AscA(U+0080)", X
    X = Empty: X = AscA(ChrW$(129)): R "AscA(U+0081)", X
    For i = 0 To 255
        If AscA(ChrA$(i)) <> i Then n = n + 1
        If ChrA$(i) <> StrConv(ChrB$(i), vbUnicode, &H409) Then n = n + 1
    Next
    X = Empty: X = n: R "ChrA and AscA agree, wrong", X
    X = Empty: X = Units(StrConv(ChrB$(128), vbUnicode, &H439)): R "a language without a code page", X
    X = Empty: X = Units(StrConv("a", vbWide)): R "wide without a LocaleID", X
    X = Empty: X = StrConv(Conversion:=vbUpperCase, String:="abc"): R "named", X
    X = Empty: X = LenB(StrConv(String:=ChrW$(&H3042), Conversion:=vbFromUnicode, LocaleID:=&H411)): R "named LocaleID", X
End Sub
#End If
