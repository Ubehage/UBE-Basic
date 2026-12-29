Attribute VB_Name = "TextFind"
' Text search at the edges of an expanded ligature and with accents: InStr, InStrRev, Replace, Split, Filter, Like
' (10-strings.md "Text search normalisation"), and the parts of StrComp's results that are not in m30-strings.
Option Explicit
Option Compare Text

Private Function J(ByVal V As Variant) As String
    If IsArray(V) Then J = UBound(V) & ":" & Join(V, "|") Else J = "?"
End Function

' What InStr, InStrRev and Replace find of the ligatures in language Id.
Private Sub Lig(ByVal Id As Long)
    Dim k As Long, a As String, b As String, w As String, s As String
    For k = 1 To 5
        a = ChrW$(Array(0, &HE6, &H152, &HFE, &HDF, &HDF)(k)): w = Mid$("aeoeTHsssz", k * 2 - 1, 2)
        b = "x" & a & "y"
        s = s & " " & w & InStr(1, b, w, Id) & InStrRev(b, w, -1, Id) & InStr(1, b, "y", Id) & Len(Replace(b, w, "-", 1, -1, Id)) & IIf(Replace(b, w, "-", 1, -1, Id) = b, "=", "")
    Next
    R Hex$(Id), s
End Sub

Public Sub Main()
    Dim X As Variant, ss As String, ae As String, F(0 To 3) As String, i As Long
    On Error Resume Next
    OpenReport
    ss = ChrW(&HDF): ae = ChrW(&HE6)
    Note "&H409: one letter of a ligature"
    Err.Clear: X = Empty: X = InStr(1, "x" & ss & "y", "s", &H409): R "InStr(xSSy, s)", X
    Err.Clear: X = Empty: X = InStr(1, "x" & ss & "y", "sy", &H409): R "InStr(xSSy, sy)", X
    Err.Clear: X = Empty: X = InStr(1, "x" & ss & "y", "xs", &H409): R "InStr(xSSy, xs)", X
    Err.Clear: X = Empty: X = InStr(1, "x" & ae & "y", "e", &H409): R "InStr(xAEy, e)", X
    Err.Clear: X = Empty: X = InStr(3, "x" & ae & "ye", "e", &H409): R "InStr(3, xAEye, e)", X
    Err.Clear: X = Empty: X = InStr(3, "x" & ae & "yae", "ae", &H409): R "InStr(3, xAEyae, ae)", X
    Err.Clear: X = Empty: X = InStr(2, "x" & ae & "yae", "ae", &H409): R "InStr(2, xAEyae, ae)", X
    Err.Clear: X = Empty: X = InStr(1, "x" & ae & "y", ae, &H409): R "InStr(xAEy, AE)", X
    Err.Clear: X = Empty: X = InStr(1, "xaey", ae, &H409): R "InStr(xaey, AE)", X
    Err.Clear: X = Empty: X = InStrRev("x" & ae & "y", "e", -1, &H409): R "InStrRev(xAEy, e)", X
    Err.Clear: X = Empty: X = InStrRev("x" & ae & "y", "a", -1, &H409): R "InStrRev(xAEy, a)", X
    Err.Clear: X = Empty: X = InStrRev("x" & ae & "y", "ey", -1, &H409): R "InStrRev(xAEy, ey)", X
    Err.Clear: X = Empty: X = InStrRev("x" & ae & "y", "ae", 2, &H409): R "InStrRev(xAEy, ae, 2)", X
    Err.Clear: X = Empty: X = InStrRev("x" & ae & "y", "ae", 1, &H409): R "InStrRev(xAEy, ae, 1)", X
    Err.Clear: X = Empty: X = Replace("x" & ae & "ye", "e", "Z", 1, -1, &H409): R "Replace(xAEye, e, Z)", X
    Err.Clear: X = Empty: X = Replace("x" & ae & "ye", "a", "Z", 1, -1, &H409): R "Replace(xAEye, a, Z)", X
    Err.Clear: X = Empty: X = Replace("x" & ae & "ye", "xa", "Z", 1, -1, &H409): R "Replace(xAEye, xa, Z)", X
    Err.Clear: X = Empty: X = Replace("x" & ae & "ye", "ey", "Z", 1, -1, &H409): R "Replace(xAEye, ey, Z)", X
    Err.Clear: X = Empty: X = Replace("X" & ae & "Ye", "aey", "Z", 1, -1, &H409): R "Replace(XAEYe, aey, Z)", X
    Err.Clear: X = Empty: X = Replace(ss & ss & "S", "ss", "Z", 1, -1, &H409): R "Replace(SS SS S, ss, Z)", X
    Err.Clear: X = Empty: X = Replace(ss & ss & "Sq", "sss", "Z", 1, -1, &H409): R "Replace(SS SS Sq, sss, Z)", X
    Err.Clear: X = Empty: X = J(Split("x" & ae & "ye", "e", -1, &H409)): R "Split(xAEye, e)", X
    Err.Clear: X = Empty: X = J(Split("x" & ae & "ye", "a", -1, &H409)): R "Split(xAEye, a)", X
    Err.Clear: X = Empty: X = J(Split("s" & ss & "s", "ss", -1, &H409)): R "Split(s SS s, ss)", X
    Note "the ligatures of each group of languages"
    For i = 0 To 8
        Lig Array(&H409, &HC07, &H405, &H406, &H41F, &H419, &H1007, &H1407, 1)(i)
    Next
    Note "left out Compare in a module with Option Compare Text, and 0"
    Err.Clear: X = Empty: X = InStr("xA", "a", 0): R "InStr(xA, a, 0)", X
    Err.Clear: X = Empty: X = InStr(1, "xA", "a", 0): R "InStr(1, xA, a, 0)", X
    Err.Clear: X = Empty: X = StrComp("a", "A", 0): R "StrComp(a, A, 0)", X
    Err.Clear: X = Empty: X = StrComp(Null, "A"): R "StrComp(Null, A)", X
    Err.Clear: X = Empty: X = StrComp("a", "A", 2): R "StrComp(a, A, 2)", X
    Err.Clear: X = Empty: X = StrComp("a", "A", 99): R "StrComp(a, A, 99)", X
    Err.Clear: X = Empty: X = StrComp("a", "A", -1): R "StrComp(a, A, -1)", X
    Err.Clear: X = Empty: X = StrComp("a", "A", 1024): R "StrComp(a, A, 1024)", X
    Err.Clear: X = Empty: X = StrComp("a", "A", 127): R "StrComp(a, A, 127)", X
    Err.Clear: X = Empty: X = StrComp("a", "A", 9): R "StrComp(a, A, 9)", X
    Err.Clear: X = Empty: X = StrComp("a", Empty, 1): R "StrComp(a, Empty, 1)", X
    Err.Clear: X = Empty: X = StrComp(12, "12", 1): R "StrComp(12, ""12"", 1)", X
    Err.Clear: X = Empty: X = InStr(1, "xA", "a", 9): R "InStr(1, xA, a, 9)", X
    Err.Clear: X = Empty: X = InStr(1, "xA", "a", 127): R "InStr(1, xA, a, 127)", X
    Err.Clear: X = Empty: X = InStr(1, "xA", "a", 1024): R "InStr(1, xA, a, 1024)", X
    Err.Clear: X = Empty: X = InStr(1, "", "a", 2): R "InStr(1, """", a, 2)", X
    Err.Clear: X = Empty: X = InStr(1, "x", "", 99): R "InStr(1, x, """", 99)", X
    Err.Clear: X = Empty: X = InStr(1, Null, "a", 99): R "InStr(1, Null, a, 99)", X
    Err.Clear: X = Empty: X = InStrRev("", "a", -1, 99): R "InStrRev("""", a, -1, 99)", X
    Err.Clear: X = Empty: X = Replace("", "a", "b", 1, -1, 99): R "Replace("""", a, b, 1, -1, 99)", X
    Err.Clear: X = Empty: X = J(Split("a", "", -1, 99)): R "Split(a, """", -1, 99)", X
    Err.Clear: X = Empty: X = J(Split("", "a", -1, 99)): R "Split("""", a, -1, 99)", X
    Note "operators"
    Err.Clear: X = Empty: X = ("a" = "A"): R "a = A", X
    Err.Clear: X = Empty: X = ("stra" & ss & "e" = "STRASSE"): R "straSSe = STRASSE", X
    Err.Clear: X = Empty: X = ("" = ChrW(0)): R """"" = Chr(0)", X
    Err.Clear: X = Empty: X = ("x" & ae Like "x??"): R "xAE Like x??", X
    Err.Clear: X = Empty: X = ("x" & ss Like "x??"): R "xSS Like x??", X
    Err.Clear: X = Empty: X = ("x" & ss Like "x?"): R "xSS Like x?", X
    Err.Clear: X = Empty: X = ("x" & ss Like "xs*"): R "xSS Like xs*", X
    Err.Clear: X = Empty: X = ("x" & ss Like "x*s"): R "xSS Like x*s", X
    Err.Clear: X = Empty: X = ("x" & ss Like "xss"): R "xSS Like xss", X
    Err.Clear: X = Empty: X = ("x" & ss Like "xs?"): R "xSS Like xs?", X
    Err.Clear: X = Empty: X = ("x" & ss Like "x[s]*"): R "xSS Like x[s]*", X
    Err.Clear: X = Empty: X = ("x" & ss Like "x[r-t]"): R "xSS Like x[r-t]", X
    Err.Clear: X = Empty: X = ("x" & ss Like "x[" & ss & "]"): R "xSS Like x[SS]", X
    Err.Clear: X = Empty: X = ("xss" Like "x[" & ss & "]"): R "xss Like x[SS]", X
    Err.Clear: X = Empty: X = ("xs" Like "x[" & ss & "]"): R "xs Like x[SS]", X
    Err.Clear: X = Empty: X = ("xs" Like "x[!" & ss & "]"): R "xs Like x[!SS]", X
    Err.Clear: X = Empty: X = ("xsss" Like "xs" & ss): R "xsss Like xsSS", X
    Err.Clear: X = Empty: X = ("x" & ss & "s" Like "xs" & ss): R "xSSs Like xsSS", X
    Err.Clear: X = Empty: X = ("B" Like "[a-c]"): R "B Like [a-c]", X
    Err.Clear: X = Empty: X = ("B" Like "[A-C]"): R "B Like [A-C]", X
    Err.Clear: X = Empty: X = ("_" Like "[Z-a]"): R "_ Like [Z-a]", X
    Note "Filter, Select Case, For"
    F(0) = "Apple": F(1) = "banana": F(2) = "xyz": F(3) = ""
    Err.Clear: X = Empty: X = J(Filter(F, "A")): R "Filter(F, A)", X
    Err.Clear: X = Empty: X = J(Filter(F, "A", True, 0)): R "Filter(F, A, True, 0)", X
    Err.Clear: X = Empty: X = J(Filter(F, "a", False)): R "Filter(F, a, False)", X
    Err.Clear: X = Empty: X = J(Filter(F, "")): R "Filter(F, """")", X
    Err.Clear: X = Empty: X = J(Filter(F, "", False)): R "Filter(F, """", False)", X
    Err.Clear: X = Empty: X = J(Filter(F, "q")): R "Filter(F, q)", X
    Err.Clear: X = Empty: X = J(Filter(Array("a1", 1, 2.5, Null), "1")): R "Filter(Array(a1, 1, 2.5, Null), 1)", X
    Err.Clear: X = Empty: X = J(Filter(Array("a1", 1, 21), "1")): R "Filter(Array(a1, 1, 21), 1)", X
    Err.Clear: X = Empty: X = J(Filter(Array(), "1")): R "Filter(Array(), 1)", X
    Err.Clear: X = Empty: X = J(Filter("a", "1")): R "Filter(""a"", 1)", X
    Err.Clear: X = Empty: X = J(Filter(F, "a", True, 99)): R "Filter(F, a, True, 99)", X
    X = "none"
    Select Case "ABC"
    Case "abc": X = "abc"
    End Select
    R "Select Case ABC / Case abc", X
    X = "none"
    Select Case "Bx"
    Case "a" To "c": X = "a To c"
    End Select
    R "Select Case Bx / Case a To c", X
    X = "none"
    ae = "Bx"
    Select Case ae
    Case Is < "BY": X = "less"
    End Select
    R "Select Case Bx / Case Is < BY", X
    CloseReport
End Sub
